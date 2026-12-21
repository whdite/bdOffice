import { execFile } from 'node:child_process'
import { lstatSync, realpathSync, renameSync, writeFileSync } from 'node:fs'
import { basename, dirname, extname, isAbsolute, join, relative } from 'node:path'
import { promisify } from 'node:util'
import { pathToFileURL } from 'node:url'
import { z } from 'zod'
import { buildBlankDocx } from '@genoffice/docx-engine'
import { createBlankPptx } from '@genoffice/pptx-engine'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import type { BrowserFileResult } from '../shared/workspace-agent-api'
import {
  copyTreeExclusiveSync,
  createFolder,
  isInsideRoot,
  movePathsInto,
  uniqueNameIn,
  type FolderErrors,
} from './folder-tree'
import { insidePath } from './document-context/file-access-policy'
import { isSameFileCaseRename, isValidRawRenameName } from './rename-validation'
import { renameStaysInApp } from './app-routing'

const path = z
  .string()
  .min(1)
  .max(4096)
  .refine((p) => isAbsolute(p) && !p.includes('\0'))
const item = z.strictObject({ workspaceId: z.string().min(1).max(128), path })
const actionSchema = z.union([
  item.extend({ kind: z.enum(['create', 'mkdir', 'rename']), name: z.string().max(255) }),
  item.extend({
    kind: z.enum(['move', 'paste']),
    destination: path,
    keepBoth: z.boolean().optional(),
  }),
  item.extend({ kind: z.enum(['copy', 'reveal', 'duplicate', 'trash']) }),
])
export const dropPaths = z.array(path).min(1).max(16)

export interface BrowserActions {
  workspaceId: string
  roots: string[]
  visibleFile(path: string): boolean
  resolve(path: string): Promise<string>
  current(): boolean
  protectedFolder(path: string): boolean
  openFiles(): string[]
  errors: FolderErrors
  copy(path: string): Promise<void>
  reveal(path: string): void
  trash(path: string): Promise<void>
  changed(from: string, to: string | undefined, directory: boolean): void
}

function existsIncludingLink(path: string) {
  try {
    lstatSync(path)
    return true
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return false
    throw error
  }
}

/** The renderer suggests a path, never a new authority. Only the visible folder tree and
 * exact tracked files participate. No overwrite or irreversible delete fallback. */
export async function runBrowserFileAction(
  raw: unknown,
  env: BrowserActions,
): Promise<BrowserFileResult> {
  const action = actionSchema.parse(raw)
  const reject = () => {
    throw new Error('workspace_browser_scope')
  }
  if (action.workspaceId !== env.workspaceId) reject()
  const source = await env.resolve(action.path)
  const targetDir = 'destination' in action ? await env.resolve(action.destination) : undefined
  const check = (requested: string, canonical: string, requireDir = false) => {
    const info = lstatSync(requested)
    if (
      info.isSymbolicLink() ||
      (!info.isFile() && !info.isDirectory()) ||
      (requireDir && !info.isDirectory()) ||
      relative(realpathSync.native(requested), canonical) ||
      (!env.roots.some((root) => insidePath(root, requested) && isInsideRoot(root, canonical)) &&
        !(info.isFile() && env.visibleFile(canonical)))
    )
      reject()
    return info
  }
  if (!env.current()) reject()
  const info = check(action.path, source)
  if (targetDir && 'destination' in action) check(action.destination, targetDir, true)
  const directory = info.isDirectory()
  const isRoot =
    directory && (env.roots.some((root) => insidePath(source, root)) || env.protectedFolder(source))
  const errors = env.errors
  if (action.kind === 'reveal') {
    env.reveal(source)
    return {}
  }
  if (action.kind === 'copy') {
    await env.copy(source)
    return {}
  }
  if ('name' in action && !isValidRawRenameName(action.name)) throw new Error(errors.badName)
  if (action.kind === 'mkdir' || action.kind === 'create') {
    if (!directory) reject()
    const dest = join(source, action.name)
    if (existsIncludingLink(dest)) throw new Error(errors.exists)
    if (action.kind === 'mkdir') {
      const result = createFolder(source, action.name, errors)
      if (!result.ok) throw new Error(result.error)
    } else {
      const ext = extname(action.name).toLowerCase()
      let data: Uint8Array | string
      if (ext === '.docx') data = await buildBlankDocx()
      else if (ext === '.pptx') data = await createBlankPptx()
      else if (ext === '.xlsx') data = await blankXlsxBuffer()
      else if (
        /\.(?:md|markdown|txt|csv|tsv|json|html?|css|xml|ya?ml|js|ts|jsx|tsx|py|log|sql|ini|toml|rs|go|java|c|cpp|h|sh)$/i.test(
          action.name,
        )
      )
        data = ext === '.json' ? '{}\n' : ''
      else throw new Error('workspace_new_text_type')
      if (!env.current()) reject()
      check(action.path, source, true)
      writeFileSync(dest, data, { flag: 'wx' })
    }
    return { path: dest }
  }
  if (action.kind === 'paste' || action.kind === 'duplicate') {
    if (isRoot && action.kind === 'duplicate') throw new Error('workspace_browser_root')
    const dir = targetDir ?? dirname(source)
    if (!env.roots.some((root) => isInsideRoot(root, dir)) && targetDir) reject()
    if (directory && insidePath(source, dir)) throw new Error('workspace_browser_nested')
    const dest = join(dir, uniqueNameIn(dir, basename(source), directory))
    if (existsIncludingLink(dest)) throw new Error(errors.exists)
    copyTreeExclusiveSync(source, dest)
    return { path: dest }
  }
  if (isRoot) throw new Error('workspace_browser_root')
  if (action.kind === 'trash') {
    if (env.openFiles().some((p) => insidePath(source, p)))
      throw new Error('workspace_browser_open')
    await env.trash(source)
    env.changed(source, undefined, directory)
    return { changed: { from: source } }
  }
  let to: string
  if (action.kind === 'rename') {
    if (
      !directory &&
      (!renameStaysInApp(source, action.name) ||
        extname(source).toLowerCase() !== extname(action.name).toLowerCase())
    )
      throw new Error('workspace_browser_extension')
    to = join(dirname(source), action.name)
    if (source === to) return { path: source }
    if (existsIncludingLink(to) && !isSameFileCaseRename(source, to)) throw new Error(errors.exists)
    renameSync(source, to)
  } else if (action.kind === 'move' && targetDir) {
    if (directory && insidePath(source, targetDir)) throw new Error('workspace_browser_nested')
    if (!relative(dirname(source), targetDir)) return { path: source }
    const dest = join(
      targetDir,
      action.keepBoth ? uniqueNameIn(targetDir, basename(source), directory) : basename(source),
    )
    if (existsIncludingLink(dest)) throw new Error('workspace_browser_conflict')
    const result = movePathsInto(
      [source],
      targetDir,
      action.keepBoth ? 'keepBoth' : 'ask',
      errors,
      {
        replaceExisting: () => {
          throw new Error('workspace_browser_conflict')
        },
      },
    )
    if (result.conflicts.length) throw new Error('workspace_browser_conflict')
    if (!result.moved.length) throw new Error(result.failed[0]?.error ?? errors.failed)
    to = result.moved[0]!.to
  } else throw new Error(errors.badArgs)
  env.changed(source, to, directory)
  return { path: to, changed: { from: source, to } }
}

/** Explorer needs a real CF_HDROP. Never interpolate a file name into a shell command. */
export async function copyBrowserItem(file: string, write: (format: string, data: Buffer) => void) {
  if (process.platform === 'win32') {
    const system = process.env.SystemRoot
    if (!system) throw new Error('workspace_clipboard_unavailable')
    await promisify(execFile)(
      join(system, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'),
      [
        '-NoProfile',
        '-NonInteractive',
        '-Command',
        "$ErrorActionPreference='Stop'; Set-Clipboard -LiteralPath $env:BDO_CLIP_FILE",
      ],
      {
        windowsHide: true,
        timeout: 6000,
        env: {
          SystemRoot: system,
          TEMP: process.env.TEMP,
          TMP: process.env.TMP,
          BDO_CLIP_FILE: file,
        },
      },
    )
    return
  }
  const url = pathToFileURL(file).href
  if (process.platform === 'darwin') write('public.file-url', Buffer.from(url))
  else write('text/uri-list', Buffer.from(url + '\r\n'))
}

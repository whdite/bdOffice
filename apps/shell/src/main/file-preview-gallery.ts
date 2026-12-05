import { opendir, realpath, stat } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import { fileCapability, fileCapabilityInfo } from '@genoffice/file-parse/file-types'
import { parseFileToText } from '@genoffice/file-parse'
import { isHiddenEntry } from './folder-tree'
import { readLocalImage, MAX_LOCAL_PREVIEW_BYTES } from './local-file-reader'
import type { FilePreviewPayload, PreviewFileEntry } from '../shared/file-preview-api'

async function previewEntry(path: string): Promise<PreviewFileEntry> {
  const info = await stat(path)
  if (!info.isFile()) throw new Error('Only regular files can be previewed.')
  return {
    name: basename(path),
    path,
    sizeBytes: info.size,
    mtimeMs: info.mtimeMs,
    capabilities: fileCapabilityInfo(path),
  }
}
/** Only the selected file and same-directory regular images are in this
 * gallery. No path supplied by the renderer is ever resolved here. */
export async function buildPreviewGallery(
  selectedPath: string,
  limit = 1000,
  includeNeighbors = true,
) {
  const selected = await realpath(selectedPath),
    first = await previewEntry(selected)
  if (first.capabilities.preview !== 'image' || !includeNeighbors)
    return { entries: [first], index: 0, omitted: false }
  const directory = dirname(selected)
  const entries = [first]
  let omitted = false,
    seen = 0
  try {
    const dir = await opendir(directory)
    for await (const child of dir) {
      if (++seen > 20000 || entries.length >= limit) {
        omitted = true
        break
      }
      if (
        !child.isFile() ||
        isHiddenEntry(directory, child.name, false) ||
        fileCapability(child.name).preview !== 'image'
      )
        continue
      const path = join(directory, child.name)
      if (path === selected) continue
      try {
        if ((await realpath(path)) !== path) continue
        entries.push(await previewEntry(path))
      } catch {
        /* changed while enumerating */
      }
    }
  } catch {
    /* selected image remains available */
  }
  entries.sort((a, b) =>
    a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }),
  )
  return { entries, index: entries.findIndex((e) => e.path === selected), omitted }
}
export async function readPreviewEntry(entry: PreviewFileEntry): Promise<FilePreviewPayload> {
  if ((await realpath(entry.path)) !== entry.path)
    throw new Error('The file reference changed; open it again.')
  const current = await previewEntry(entry.path)
  if (current.capabilities.preview === 'image') {
    try {
      return {
        entry: current,
        kind: 'image',
        ...(await readLocalImage(current.path, { purpose: 'preview' })),
      }
    } catch (error) {
      return {
        entry: current,
        kind: 'metadata',
        reason: error instanceof Error ? error.message : String(error),
      }
    }
  }
  if (current.capabilities.preview === 'text' && current.sizeBytes <= MAX_LOCAL_PREVIEW_BYTES) {
    const parsed = await parseFileToText(current.path, { maxChars: 64000 })
    if (parsed.ok && typeof parsed.text === 'string')
      return {
        entry: current,
        kind: 'text',
        text: parsed.text.slice(0, 64000),
        truncated: parsed.text.length > 64000,
      }
  }
  return {
    entry: current,
    kind: 'metadata',
    reason:
      current.capabilities.preview === 'metadata'
        ? 'Content preview is not supported for this file type.'
        : undefined,
  }
}

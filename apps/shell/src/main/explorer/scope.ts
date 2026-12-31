import { dirname, relative, basename, win32 } from 'node:path'
import { lstat } from 'node:fs/promises'
import { officeWorkflow } from '@genoffice/agent-core/office-workflows'
import type { AgentToolCall } from '@genoffice/agent-core'

// Explorer is a file action surface. A prompt cannot opt into machine control,
// remote delivery, arbitrary paths or an edit of the selected original.
export interface ExplorerScope {
  folder: string
  inputs: string[]
  created: Set<string>
  deliver: boolean
}
const readNames = new Set([
  'agent.update_plan',
  'workspace.file_info',
  'workspace.read_file',
  'office.inspect',
  'office.read',
  'docx.read',
  'docx.inspect',
  'docx.search',
  'docx.read_comments',
  'docx.read_revisions',
  'xlsx.read',
  'xlsx.inspect',
  'xlsx.search',
  'xlsx.list_sheets',
  'pptx.read',
  'pptx.inspect',
  'pdf.read',
  'pdf.inspect',
  'pdf.search',
  'md.read',
  'md.search',
  'html.read',
  'html.inspect',
  'html.search',
])
const outputs = new Set(['docx.create', 'xlsx.create', 'pptx.create', 'md.create', 'html.create'])
const exportsToFile = new Set(['pdf.export_pages', 'office.export'])
export function explorerToolAllowed(name: string, deliver: boolean) {
  return (
    readNames.has(name) ||
    (deliver &&
      (outputs.has(name) ||
        exportsToFile.has(name) ||
        (name !== 'office.templates' && officeWorkflow(name)?.name === name)))
  )
}
export async function checkExplorerCall(
  scope: ExplorerScope,
  call: AgentToolCall,
  canonical: (path: string) => Promise<string>,
) {
  if (!explorerToolAllowed(call.name, scope.deliver))
    return 'This Explorer task only supports local file reads and new copies.'
  const { name, input } = call
  const allowed = (p: string) =>
    scope.inputs.some((s) => relative(s, p) === '') || scope.created.has(p)
  // Reject a device/network path before resolving it, even when the leaf is missing.
  const local = (p: unknown): p is string =>
    typeof p === 'string' &&
    p.length > 0 &&
    !/^[\\/]{2}/.test(p) &&
    !p.includes('\0') &&
    !p.slice(win32.parse(p).root.length).includes(':')
  if (!local(scope.folder)) return 'Use a local output directory.'
  const directory = await canonical(scope.folder)
  if (relative(directory, scope.folder)) return 'The Explorer output folder changed.'
  const read = async (p: unknown) => local(p) && allowed(await canonical(p))
  if (name === 'docx.create' && input.copyFrom !== undefined && !(await read(input.copyFrom)))
    return 'Select the original document as an input.'
  if (officeWorkflow(name)) {
    if (!Array.isArray(input.files) || !input.files.length)
      return 'Supply the selected source files.'
    for (const p of input.files) if (!(await read(p))) return 'Read only the selected files.'
    if (input.reference !== undefined && !(await read(input.reference)))
      return 'Select the reference as an input too.'
    if (
      input.outputDir !== undefined &&
      (!local(input.outputDir) || relative(await canonical(input.outputDir), directory))
    )
      return 'Use the configured output directory.'
    return
  }
  if (readNames.has(name) || exportsToFile.has(name)) {
    if (name === 'agent.update_plan') return
    if (!(await read(input.path))) return 'Read only the selected files.'
  }
  if (outputs.has(name) || exportsToFile.has(name)) {
    const target = exportsToFile.has(name) ? input.outputPath : input.path
    if (!local(target) || !basename(target)) return 'Supply a new output filename.'
    const full = await canonical(target)
    if (relative(dirname(full), directory) || allowed(full))
      return 'Create a new copy in the configured directory.'
    const stat = await lstat(full).catch((e: NodeJS.ErrnoException) => {
      if (e.code !== 'ENOENT') throw e
    })
    if (stat) return 'That file already exists. Choose a new file name.'
    // Do not let a custom prompt turn a simple creation into an arbitrary media read.
    if (
      input.pageMotion ||
      input.media ||
      input.templateId ||
      input.userTemplateId ||
      input.templatePages ||
      input.resourceIds
    )
      return 'External assets are unavailable in Explorer tasks.'
  }
}

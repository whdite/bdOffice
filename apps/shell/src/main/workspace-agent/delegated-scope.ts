import { isAbsolute, relative, resolve } from 'node:path'
import {
  declaredEditorToolCapability,
  isObservation,
  type AgentToolCall,
} from '@genoffice/agent-core'
import type { TableCheck } from './delegated-delivery'
import { isPptMasterAssetUrl } from '@genoffice/pipelines/slides/draft-layout'

/** Set by the paired task endpoint when it creates a dedicated session. */
export interface DelegatedScope {
  bindingId: string
  parentTaskId: string
  projectId: string
  artifactHome?: string
  inputs: string[]
  outputs: string[]
  tableChecks?: TableCheck[]
}
const readable = new Set([
  'workspace.list',
  'workspace.list_files',
  'workspace.search',
  'workspace.search_files',
  'workspace.file_info',
  'workspace.get_file_metadata',
  'workspace.read_file',
  'office.inspect',
  'office.read',
  'docx.tools',
  'docx.read',
  'docx.read_blocks',
  'docx.search',
  'xlsx.read',
  'xlsx.read_range',
  'xlsx.list_sheets',
  'xlsx.search',
  'pptx.read',
  'pptx.search_templates',
  'pptx.get_template',
  'pptx.search_resources',
  'pptx.get_resource',
  'pptx.resolve_resource',
  'pptx.read_slides',
  'pptx.search',
  'pdf.read',
  'pdf.read_pages',
  'pdf.extract_text',
  'pdf.search',
  'pdf.extract_images',
  'md.read',
  'md.inspect',
  'md.search',
  'html.read',
  'agent.update_plan',
])
const writable = new Set([
  'office.save',
  'docx.save',
  'xlsx.save',
  'pptx.save',
  'docx.create',
  'xlsx.create',
  'md.create',
  'html.create',
  'pptx.create',
  'docx.edit',
  'docx.format',
  'docx.insert_content',
  'docx.replace_blocks',
  'xlsx.edit',
  'xlsx.write_range',
  'xlsx.set_formula',
  'xlsx.create_chart',
  'xlsx.edit_chart',
  'xlsx.format_range',
  'xlsx.insert_sheet',
  'xlsx.delete_sheet',
  'xlsx.sort',
  'xlsx.filter',
  'pptx.edit',
  'md.edit',
  'md.save',
  'md.replace_text',
  'md.replace_lines',
  'md.append',
  'html.edit',
  'pdf.annotate',
  'office.edit',
])
const fileBearingKeys =
  /^(?:url|src|file|filePath|imagePath|imageUrl|sourcePath|outputPath|resourcePath|referenceImageUrls|templatePath|out)$/i
function externalInput(value: unknown): boolean {
  if (Array.isArray(value)) return value.some(externalInput)
  if (!value || typeof value !== 'object') return false
  return Object.entries(value).some(
    ([k, v]) =>
      (fileBearingKeys.test(k) &&
        v !== undefined &&
        !((k === 'url' || k === 'imageUrl') && typeof v === 'string' && isPptMasterAssetUrl(v))) ||
      externalInput(v),
  )
}
export function delegateToolName(name: string): boolean {
  return (
    readable.has(name) || writable.has(name) || name === 'docx.call' || name === 'office.export'
  )
}
export function delegateToolError(
  scope: DelegatedScope,
  root: string,
  call: AgentToolCall,
): string | undefined {
  if (!delegateToolName(call.name)) return 'This tool is outside the delegated Office task.'
  if (call.name === 'agent.update_plan') return
  const { outputPath, ...args } = call.input
  if (call.name === 'office.export') {
    if (typeof outputPath !== 'string' || !scope.outputs.includes(outputPath))
      return 'Choose a named output for export.'
  } else if (outputPath !== undefined) return 'Unexpected alternate output path.'
  if (
    [
      'pptx.search_templates',
      'pptx.get_template',
      'pptx.search_resources',
      'pptx.get_resource',
      'pptx.resolve_resource',
    ].includes(call.name)
  )
    return
  if (externalInput(args)) return 'Use the staged Office documents and authorized result names.'
  const nested =
    call.name === 'docx.call' ||
    (['docx.edit', 'office.edit'].includes(call.name) && args.kind === 'word_tool')
  const word = nested ? String(args.name ?? '') : undefined
  const capability =
    word === 'guide'
      ? 'read'
      : word
        ? declaredEditorToolCapability(
            {
              name: word,
              input:
                typeof args.args === 'object' && args.args !== null
                  ? (args.args as Record<string, unknown>)
                  : {},
            },
            'docs',
          )
        : undefined
  if (
    nested &&
    (!capability ||
      capability === 'external' ||
      ['run_cli', 'run_genoffice', 'execute_slide_script'].includes(word!))
  )
    return 'This Word operation is outside the delegated task.'
  const write = nested ? !isObservation(capability!) : writable.has(call.name)
  const requested = typeof call.input.path === 'string' ? call.input.path : '.'
  const path = relative(root, resolve(root, requested)).replaceAll('\\', '/')
  if (isAbsolute(requested) || path === '..' || path.startsWith('../'))
    return 'Choose a task-relative file.'
  if (
    !write &&
    [
      'workspace.list',
      'workspace.list_files',
      'workspace.search',
      'workspace.search_files',
    ].includes(call.name) &&
    ['', 'inputs'].includes(path)
  )
    return
  if (scope.outputs.includes(path) || (!write && scope.inputs.includes(path))) return
  return write
    ? 'Only the named output copies may be changed.'
    : 'This file is outside the delegated task.'
}

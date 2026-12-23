import type { AgentSkill } from './skill'
import type { AgentToolDef, ToolExecution } from './types'
import type { ToolCapability } from './tool-capability'
import { validateToolInput } from './tool-input-schema'

export type EditorKind = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html'
export const editorModes: Record<EditorKind, readonly OfficeMode[]> = {
  docs: ['word', 'templates', 'import', 'pdf', 'print'],
  sheets: ['merge', 'split', 'templates', 'import', 'pdf', 'print'],
  slides: ['slides', 'templates', 'import', 'pdf', 'print'],
  pdf: ['pdf', 'print'],
  markdown: ['pdf', 'print'],
  html: ['pdf', 'print'],
}
export const editorImports: Partial<Record<EditorKind, string>> = {
  docs: 'wps',
  sheets: 'et',
  slides: 'dps',
}
export const templateFormats: Partial<Record<EditorKind, readonly string[]>> = {
  docs: ['docx', 'dotx'],
  sheets: ['xlsx', 'xltx'],
  slides: ['pptx', 'potx'],
}
export function allowsOperation(kind: string, mode: unknown): mode is OfficeMode {
  return Object.hasOwn(editorModes, kind) && editorModes[kind as EditorKind].some((m) => m === mode)
}
export type OfficeMode =
  'import' | 'merge' | 'split' | 'word' | 'slides' | 'pdf' | 'print' | 'templates'
export type Family = 'docx' | 'xlsx' | 'pptx'
export interface Source {
  id: string
  name: string
  ext: string
  bytes: number
  template?: boolean
  origin?: string
}
export interface Plan {
  mode: OfficeMode
  ids: string[]
  template?: string
  header?: number
  group?: string
  sheet?: string
  aliases?: string
  formula?: 'preserve' | 'values'
  profile?: 'official' | 'academic' | 'contract' | 'sample'
  theme?: 'ink' | 'ocean' | 'amber' | 'sample'
  exclude?: string
  pdfTarget?: 'docx' | 'xlsx' | 'pptx' | 'pdf'
}
export type OfficeRequest =
  | { action: 'start'; mode: OfficeMode }
  | { action: 'pick'; mode: OfficeMode; sample?: boolean }
  | { action: 'folder' }
  | { action: 'page'; id: string; slot: number; page: number }
  | { action: 'templates' }
  | { action: 'remove' | 'open' | 'print' | 'reveal'; id: string }
  | { action: 'prepare'; plan: Plan }
  | { action: 'commit' | 'discard'; id: string }
  | { action: 'cancel' }
export interface OfficeRow {
  source: string
  sourceId?: string
  slot?: number
  pages?: number
  image?: string
  page?: number
  library?: boolean
  name: string
  note: string
  error?: boolean
  output?: string
  preview?: string[][]
}
export interface OfficeReply {
  current?: Source
  saveRequired?: boolean
  message?: string
  files?: Source[]
  rows?: OfficeRow[]
  folder?: string
  image?: string
  job?: string
  error?: string
}
type Field = {
  type: 'string' | 'array' | 'integer' | 'boolean'
  description: string
  enum?: string[]
  minLength?: number
  maxLength?: number
  minimum?: number
  maximum?: number
  items?: Field
  minItems?: number
  maxItems?: number
}
const text = (description: string, maxLength = 512): Field => ({
  type: 'string',
  description,
  minLength: 1,
  maxLength,
})
const choice = (description: string, ...values: string[]): Field => ({
  type: 'string',
  description,
  enum: values,
})
const sheetFields: Record<string, Field> = {
  sheet: text('Exact sheet name, * for all visible sheets, omit for first.'),
  header: {
    type: 'integer',
    minimum: 1,
    maximum: 1048576,
    description: 'Header row, starting at 1.',
  },
  aliases: text('Header aliases, e.g. 科室=部门，员工=姓名', 4096),
  formula: choice(
    'Default preserve. Use values only when explicitly authorized to discard formulas.',
    'preserve',
    'values',
  ),
}
type Spec = {
  name: string
  mode: OfficeMode
  description: string
  properties?: Record<string, Field>
  required?: string[]
}
const reference = text('Reference file or tpl: ID from the template list.', 4096)
const specs: Spec[] = [
  {
    name: 'office.import',
    mode: 'import',
    description: 'Import WPS, ET or DPS files into editable DOCX, XLSX or PPTX working copies.',
  },
  {
    name: 'docx.apply_reference',
    mode: 'word',
    description:
      'Transfer formatting and page settings from a Word sample to drafts while preserving their text and objects.',
    properties: { reference },
    required: ['reference'],
  },
  {
    name: 'docx.apply_profile',
    mode: 'word',
    description: 'Typeset existing Word drafts as 公文, 论文 or 合同 and check the result.',
    properties: {
      profile: choice(
        '公文 official, 论文 academic, 合同 contract.',
        'official',
        'academic',
        'contract',
      ),
    },
    required: ['profile'],
  },
  {
    name: 'xlsx.consolidate',
    mode: 'merge',
    description:
      'Align table headers and combine detail rows across files/sheets into one new workbook with sources. Not sheet import.',
    properties: sheetFields,
  },
  {
    name: 'xlsx.split',
    mode: 'split',
    description: 'Split one workbook into separate XLSX files by column value.',
    properties: { ...sheetFields, group: text('Exact column heading after aliases.') },
    required: ['group'],
  },
  {
    name: 'pptx.restyle',
    mode: 'slides',
    description:
      'Restyle existing decks, reflow simple slides, preserve complex objects and audit the result.',
    properties: {
      reference,
      theme: choice('Use a preset OR a reference deck.', 'ink', 'ocean', 'amber'),
      exclude: text('Slides to preserve, e.g. 1,3-5.'),
    },
  },
  {
    name: 'office.batch_convert',
    mode: 'pdf',
    description: 'Convert office files to PDF, or PDFs to DOCX/XLSX/PPTX. One target per batch.',
    properties: { target: choice('Output format.', 'pdf', 'docx', 'xlsx', 'pptx') },
    required: ['target'],
  },
  {
    name: 'office.print_bundle',
    mode: 'print',
    description:
      'Assemble a checked PDF in input order for printing. Never sends anything to a printer.',
  },
  {
    name: 'office.templates',
    mode: 'templates',
    description:
      'List local templates (optional query), import copies of files to the library or create a new document from a listed tpl: ID.',
    properties: {
      action: choice(
        'list, import from files, or create from templateId.',
        'list',
        'import',
        'create',
      ),
      query: text('Template name contains.'),
      templateId: text('Exact tpl: ID from list.'),
    },
    required: ['action'],
  },
]
export const officeWorkflows = specs
export function officeWorkflow(name: string) {
  return specs.find((s) => s.name === name || s.name.replace('.', '_') === name)
}
export function workflowCapability(
  name: string,
  input: Record<string, unknown>,
): ToolCapability | undefined {
  const spec = officeWorkflow(name)
  if (!spec) return
  if (spec.mode === 'templates' && input.action === 'list') return 'read'
  return input.preview === true ? 'preview' : 'external'
}

export function workflowFields(spec: Spec, editor = false): Record<string, Field> {
  const files: Field = {
    type: 'array',
    minItems: 1,
    maxItems: spec.mode === 'split' ? 1 : 60,
    items: text('Input', 4096),
    description: editor
      ? '@current or attached @0, @1 etc in desired order. Defaults to @current.'
      : 'Ordered saved source paths. Required except template list/create.',
  }
  return {
    files,
    ...spec.properties,
    ...(!editor
      ? { outputDir: text('Existing allowed output directory. Omit for host default.', 4096) }
      : {}),
    preview: {
      type: 'boolean',
      description:
        'True for a dry run only. Default checks and saves new copies, never overwrites.',
    },
  }
}
export function workflowRequired(spec: Spec, editor = false) {
  return [...(!editor && spec.mode !== 'templates' ? ['files'] : []), ...(spec.required ?? [])]
}
export function workflowDefinition(spec: Spec, editor = false): AgentToolDef {
  return {
    name: editor ? spec.name.replace('.', '_') : spec.name,
    description: spec.description,
    inputSchema: {
      type: 'object',
      properties: workflowFields(spec, editor),
      required: workflowRequired(spec, editor),
      additionalProperties: false,
    },
  }
}
export function workflowError(
  name: string,
  input: Record<string, unknown>,
  editor = false,
): string | null {
  const spec = officeWorkflow(name)
  if (!spec) return 'Unknown office workflow.'
  const invalid = validateToolInput(workflowDefinition(spec, editor).inputSchema, input)
  if (invalid) return invalid
  if (spec.mode === 'templates') {
    if (input.action !== 'import' && input.files !== undefined)
      return 'Only template import accepts files.'
    if (!editor && input.action === 'import' && !input.files)
      return 'Template import requires files.'
    if ((input.action === 'create') !== (input.templateId !== undefined))
      return 'Supply templateId only for create.'
    if (input.action !== 'list' && input.query !== undefined) return 'Only list accepts query.'
    if (input.action !== 'create' && input.outputDir !== undefined)
      return 'Only create accepts outputDir.'
  }
  if (input.reference && input.theme) return 'Choose reference or theme, not both.'
  return null
}

export interface WorkflowRow {
  name: string
  source: string
  note: string
  error?: boolean
  path?: string
  sha256?: string
  templateId?: string
  uncertain?: boolean
  preview?: string[][]
}
export interface WorkflowResult {
  effect: 'not_applied' | 'applied' | 'unknown'
  status: 'listed' | 'preview' | 'saved' | 'partial' | 'failed'
  rows: WorkflowRow[]
  message?: string
  templates?: Array<{ id: string; name: string; origin?: string }>
  total?: number
}
export function workflowFailure(error: unknown): WorkflowResult {
  return {
    status: 'failed',
    effect: 'not_applied',
    rows: [],
    message: error instanceof Error ? error.message.slice(0, 420) : 'File operation failed.',
  }
}
export function workflowExecution(reply: WorkflowResult): ToolExecution {
  const { status, effect, rows } = reply
  const count = rows.filter((r) => r.sha256).length
  const copies = rows.flatMap((r) =>
    r.sha256 && r.path && !r.templateId ? [{ path: r.path, sha256: r.sha256 }] : [],
  )
  return {
    output: JSON.stringify(reply),
    summary:
      reply.message ??
      (status === 'listed'
        ? '模板 ' + reply.total
        : status === 'preview'
          ? '预演完成，未保存'
          : '已保存 ' + count + ' 份副本，失败 ' + rows.filter((r) => r.error).length + ' 项'),
    isError: status === 'partial' || status === 'failed',
    effect,
    mutated: count > 0,
    ...(copies.length ? { savedCopies: copies } : {}),
    ...(effect !== 'not_applied' ? { externalEffect: effect } : {}),
  }
}
export const workflowGuide =
  'Prefer the dedicated file tools for sample formatting, professional layouts, header consolidation, splitting, deck restyling, templates and batch PDF work. A normal call validates and writes separate copies in one step. Do not call preview first unless requested. Originals stay unchanged. Report verified output paths, failed rows and warnings. Never retry written or uncertain rows or claim physical printing.'
type Attachment = { path: string; name?: string }
export interface WorkflowBridge {
  runWorkflow(id: string, name: string, input: Record<string, unknown>): Promise<WorkflowResult>
  cancelWorkflow(id: string): Promise<void>
}
export function createOfficeWorkflowSkill(
  kind: EditorKind,
  attachments: () => readonly Attachment[] = () => [],
  bridge: WorkflowBridge | undefined = (globalThis as { editorFiles?: WorkflowBridge }).editorFiles,
): AgentSkill {
  const available = specs.filter((spec) => allowsOperation(kind, spec.mode))
  return {
    id: 'office-workflows',
    tools: bridge ? available.map((s) => workflowDefinition(s, true)) : [],
    systemPrompt: bridge
      ? workflowGuide +
        ' Use @current for the saved tab, @0 etc for listed attachments including reference. Do not invent paths. If there are unsaved edits, save first only if authorized.'
      : '',
    buildContext: () =>
      bridge
        ? JSON.stringify({
            workflowAttachments: attachments().map((a, i) => ({
              id: '@' + i,
              name: a.name ?? a.path.split(/[\\/]/).pop(),
            })),
          })
        : '',
    async executeTool(call, signal) {
      const spec = officeWorkflow(call.name)
      let started = false
      try {
        if (!bridge || !spec || !available.includes(spec))
          throw Error('Unavailable in this editor.')
        const error = workflowError(call.name, call.input, true)
        if (error) throw Error(error)
        signal?.throwIfAborted()
        const list = attachments()
        function source(key: string) {
          if (key === '@current') return key
          const attachment = /^@\d+$/.test(key) ? list[Number(key.slice(1))] : undefined
          if (!attachment) throw Error('Use @current or a listed attachment ID.')
          return attachment.path
        }
        const input = { ...call.input }
        if (spec.mode !== 'templates' || input.action === 'import')
          input.files = ((input.files as string[] | undefined) ?? ['@current']).map(source)
        if (typeof input.reference === 'string' && !input.reference.startsWith('tpl:'))
          input.reference = source(input.reference)
        const id = crypto.randomUUID()
        const stop = () => {
          void bridge.cancelWorkflow(id).catch(() => {})
        }
        signal?.addEventListener('abort', stop, { once: true })
        try {
          started = true
          return workflowExecution(await bridge.runWorkflow(id, spec.name, input))
        } finally {
          signal?.removeEventListener('abort', stop)
        }
      } catch (e) {
        const failure = workflowFailure(e)
        if (started && workflowCapability(call.name, call.input) === 'external')
          failure.effect = 'unknown'
        return workflowExecution(failure)
      }
    },
  }
}

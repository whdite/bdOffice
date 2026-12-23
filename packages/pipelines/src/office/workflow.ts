import {
  officeWorkflow,
  workflowError,
  workflowFailure,
  type WorkflowResult,
  type WorkflowRow,
  type Plan,
  type Source,
  type OfficeRow,
} from '@genoffice/agent-core/office-workflows'
import { OfficeJobs, type Host } from './jobs'

export interface WorkflowHost extends Omit<
  Host,
  'choose' | 'directory' | 'open' | 'reveal' | 'trash'
> {
  resolve: (value: string, purpose: 'read' | 'directory') => Promise<string>
  display?: (path: string) => string
}
const noUI = async (): Promise<never> => {
  throw Error('Interactive operations are not available to models.')
}
function fail(cause: unknown) {
  return workflowFailure(cause)
}

/** One isolated session per invocation. No dialog, reusable IPC handle, arbitrary command or overwrite. */
export async function runOfficeWorkflow(
  host: WorkflowHost,
  name: string,
  input: Record<string, unknown>,
  signal?: AbortSignal,
): Promise<WorkflowResult> {
  const spec = officeWorkflow(name)
  if (!spec) return fail(Error('Unknown workflow'))
  const invalid = workflowError(name, input)
  if (invalid) return fail(Error(invalid))
  let committing = false
  let jobs: OfficeJobs | undefined
  const stop = () => {
    void jobs?.request({ action: 'cancel' })
  }
  try {
    signal?.throwIfAborted()
    const output =
      typeof input.outputDir === 'string'
        ? await host.resolve(input.outputDir, 'directory')
        : undefined
    const session = (jobs = new OfficeJobs({
      ...host,
      previewOnly: input.preview === true,
      defaultFolder: () => output ?? host.defaultFolder(),
      choose: noUI,
      directory: noUI,
      open: noUI,
      reveal: noUI,
      trash: noUI,
    }))
    signal?.addEventListener('abort', stop, { once: true })
    async function catalog() {
      signal?.throwIfAborted()
      const library = await session.request({ action: 'templates' })
      if (library.error) throw Error(library.error)
      return (library.files ?? []).map((f) => ({ file: f, id: session.receipt(f.id).templateId! }))
    }
    async function template(id: string) {
      const found = (await catalog()).find((t) => t.id === id)
      if (!found) throw Error('模板缺失或版本已改变，请重新查询模板库。')
      return found.file
    }
    if (spec.mode === 'templates' && input.action === 'list') {
      const query = String(input.query ?? '')
        .trim()
        .toLowerCase()
      const hits = (await catalog()).filter((t) => t.file.name.toLowerCase().includes(query))
      return {
        status: 'listed',
        rows: [],
        effect: 'not_applied',
        total: hits.length,
        templates: hits
          .slice(0, 60)
          .map(({ id, file }) => ({ id, name: file.name, origin: file.origin })),
      }
    }
    const select = async (path: string) => {
      signal?.throwIfAborted()
      if (!path.trim() || path.includes('\0')) throw Error('文件路径为空或无效。')
      return session.select(await host.resolve(path, 'read'))
    }
    const files: Source[] = []
    if (spec.mode === 'templates' && input.action === 'create')
      files.push(await template(String(input.templateId)))
    else for (const path of input.files as string[]) files.push(await select(path))
    if (spec.mode === 'pdf' && input.target !== 'pdf' && files.some((f) => f.ext !== 'pdf'))
      throw Error('转换为 Office 文件时，所有输入都必须是 PDF。')
    const plan: Plan = { mode: spec.mode, ids: files.map((f) => f.id) }
    for (const key of [
      'sheet',
      'header',
      'group',
      'aliases',
      'formula',
      'profile',
      'theme',
      'exclude',
    ] as const) {
      if (input[key] !== undefined) Object.assign(plan, { [key]: input[key] })
    }
    if (spec.mode === 'pdf') plan.pdfTarget = input.target as Plan['pdfTarget']
    if (typeof input.reference === 'string') {
      const ref = input.reference.startsWith('tpl:')
        ? await template(input.reference)
        : await select(input.reference)
      plan.template = ref.id
      if (spec.mode === 'word') plan.profile = 'sample'
      else plan.theme = 'sample'
    }
    signal?.throwIfAborted()
    const draft = await session.request({ action: 'prepare', plan })
    if (draft.error) throw Error(draft.error)
    signal?.throwIfAborted()
    // Avoid publishing a partially validated batch. Per-file failures during publication
    // are reported individually with the paths of all successfully verified copies.
    const failed = !draft.job || draft.rows?.some((r) => r.error)
    committing = !failed && input.preview !== true
    const result = committing ? await session.request({ action: 'commit', id: draft.job! }) : draft
    if (result.error) return fail(Error(result.error))
    const display = host.display ?? ((p: string) => p)
    const rows: WorkflowRow[] = (result.rows ?? []).map((r: OfficeRow, i) => {
      const { uncertainPath, sha256 } = session.outcome(r)
      const saved = r.output ? session.receipt(r.output) : undefined
      const path = uncertainPath ?? saved?.path
      return {
        source: r.source,
        name: r.name,
        note: r.note.slice(0, 420),
        ...(r.error ? { error: true } : {}),
        ...(uncertainPath ? { uncertain: true } : {}),
        ...(path && !saved?.templateId ? { path: display(path) } : {}),
        ...(saved?.templateId ? { templateId: saved.templateId } : {}),
        ...(sha256 ? { sha256 } : {}),
        ...(i < 3 && r.preview
          ? {
              preview: r.preview
                .slice(0, 4)
                .map((line) => line.slice(0, 6).map((v) => String(v).slice(0, 90))),
            }
          : {}),
      }
    })
    const count = rows.filter((r) => r.sha256).length
    const uncertain = rows.some((r) => r.uncertain)
    if (failed)
      return {
        status: 'failed',
        effect: 'not_applied',
        message: '预演未通过，未保存本批文件。请检查失败项。',
        rows,
      }
    if (!committing) return { status: 'preview', effect: 'not_applied', rows }
    return {
      status: count === rows.length && count > 0 ? 'saved' : count ? 'partial' : 'failed',
      effect: uncertain ? 'unknown' : count ? 'applied' : 'not_applied',
      rows,
    }
  } catch (error) {
    const failure = fail(error)
    if (committing) failure.effect = 'unknown'
    return failure
  } finally {
    signal?.removeEventListener('abort', stop)
    jobs?.close()
  }
}

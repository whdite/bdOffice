import { checkOfficeOutput } from '@genoffice/office-core'
import { basename, dirname, extname, join, delimiter } from 'node:path'
import { randomUUID, createHash } from 'node:crypto'
import {
  lstat,
  stat,
  mkdir,
  readFile,
  writeFile,
  readdir,
  realpath,
  rm,
  mkdtemp,
  copyFile,
} from 'node:fs/promises'
import { constants } from 'node:fs'
import { Worker } from 'node:worker_threads'
import { convertOfficeImport } from '@genoffice/file-parse'
import { fileCapability } from '@genoffice/file-parse/file-types'
import type {
  OfficeMode,
  OfficeRequest,
  Source,
  OfficeRow,
  Plan,
  OfficeReply,
} from '@genoffice/agent-core/office-workflows'
import {
  allowsOperation,
  editorImports,
  templateFormats,
  type EditorKind,
} from '@genoffice/agent-core/office-workflows'

import type { Run } from './pipeline'
import type { Input, Result } from './package'

export const filters: Record<OfficeMode, string[]> = {
  import: ['wps', 'et', 'dps'],
  merge: ['xlsx', 'csv', 'tsv', 'xls', 'xlsb', 'ods', 'et'],
  split: ['xlsx', 'csv', 'tsv', 'xls', 'xlsb', 'ods', 'et'],
  word: ['docx', 'doc', 'odt', 'wps', 'dotx'],
  slides: ['pptx', 'potx', 'ppt', 'odp', 'dps'],
  pdf: [
    'pdf',
    'docx',
    'xlsx',
    'pptx',
    'md',
    'html',
    'csv',
    'xls',
    'et',
    'dps',
    'wps',
    'doc',
    'ppt',
  ],
  print: [
    'pdf',
    'docx',
    'xlsx',
    'pptx',
    'md',
    'html',
    'csv',
    'xls',
    'et',
    'dps',
    'wps',
    'doc',
    'ppt',
  ],
  templates: ['docx', 'dotx', 'pptx', 'potx', 'xlsx', 'xltx'],
}
export type Host = {
  editor?: EditorKind
  currentPath?: () => string | undefined
  choose: (extensions: string[], single: boolean) => Promise<string[]>
  directory: () => Promise<string | undefined>
  open: (path: string, print: boolean) => Promise<void>
  reveal: (path: string) => void
  trash: (file: string) => Promise<void>
  allowed: (path: string) => boolean
  dirty: (path: string) => Promise<boolean>
  library: string
  extraTemplates?: () => Promise<Array<{ path: string; name: string; origin: string }>>
  render?: (data: Uint8Array, page: number, width: number, height: number) => Promise<string>
  scratch: string
  defaultFolder: () => string
  previewOnly?: boolean
  witness?: (path: string, data: Uint8Array) => void
  canWrite?: (path: string) => boolean
  runner: () => {
    run(
      args: string[],
      options: { timeoutMs: number; signal: AbortSignal; env: NodeJS.ProcessEnv },
    ): Promise<{ ok: boolean; json?: { status: 'ok' } | { status: 'error'; message: string } }>
  }
  binary?: string
  transform: (run: Run, signal: AbortSignal) => Promise<Result[]>
  progress?: (text: string) => void
}
export function threadRun(workerPath: string, run: Run, signal: AbortSignal): Promise<Result[]> {
  signal.throwIfAborted()
  return new Promise((resolve, reject) => {
    const worker = new Worker(workerPath, {
      workerData: run,
      resourceLimits: { maxOldGenerationSizeMb: 1024 },
    })
    const stop = () => {
      void worker.terminate()
      reject(Error('已取消'))
    }
    const timeout = setTimeout(() => {
      void worker.terminate()
      reject(Error('处理超时，请缩小文件范围'))
    }, 180000)
    signal.addEventListener('abort', stop, { once: true })
    worker.once('message', (msg: { results?: Result[]; error?: string }) => {
      if (msg.results) resolve(msg.results)
      else reject(Error(msg.error || '无法处理文件'))
    })
    worker.once('error', reject)
    worker.once('exit', (code) => {
      clearTimeout(timeout)
      signal.removeEventListener('abort', stop)
      if (code !== 0) reject(Error('工作进程退出，请检查文件或缩小处理范围'))
    })
  })
}
const extension = (name: string) => extname(name).toLowerCase().slice(1)
const errorText = (e: unknown) => (e instanceof Error ? e.message.slice(0, 400) : '操作未完成')
const hash = (data: Uint8Array) => createHash('sha256').update(data).digest('hex')
const clean = (s: string) =>
  Array.from(basename(s), (ch) => (ch.charCodeAt(0) < 32 || /[<>:"/\\|?*]/.test(ch) ? '_' : ch))
    .join('')
    .replace(/[ .]+$/, '')
const maxBytes = 160 * 1024 * 1024
interface Handle extends Source {
  path: string
  version: string
  generated?: boolean
}
interface Draft {
  id: string
  outputs: Array<{ row: OfficeRow; data: Uint8Array; digest: string; pdf?: Uint8Array }>
  sources: Handle[]
  folder: string
  inLibrary: boolean
  expires: number
  rows: OfficeRow[]
}
async function version(path: string) {
  const s = await lstat(path, { bigint: true })
  if (!s.isFile() || s.isSymbolicLink() || s.size > BigInt(maxBytes))
    throw Error('只接受 160 MB 以内的常规文件')
  return [s.dev, s.ino, s.size, s.mtimeNs, s.ctimeNs].join('/')
}
function show(h: Handle): Source {
  return {
    id: h.id,
    name: h.name,
    ext: h.ext,
    bytes: h.bytes,
    template: !!h.template,
    origin: h.origin,
  }
}

export class OfficeJobs {
  private readonly pendingWrites = new WeakMap<OfficeRow, string>()
  private readonly digests = new WeakMap<OfficeRow, string>()
  outcome(row: OfficeRow) {
    return { uncertainPath: this.pendingWrites.get(row), sha256: this.digests.get(row) }
  }
  private readonly handles = new Map<string, Handle>()
  private folder = ''
  private active?: AbortController
  private draft?: Draft
  private expiry?: NodeJS.Timeout

  get hasPendingWork(): boolean {
    return !!this.active || !!this.draft
  }

  constructor(private readonly host: Host) {}
  // Only the trusted host resolves handles into paths, never the renderer IPC.
  receipt(id: string) {
    const h = this.ref(id)
    return {
      path: h.path,
      templateId: h.template ? 'tpl:' + hash(Buffer.from(h.path + '\0' + h.version)) : undefined,
    }
  }
  private writable(path: string) {
    return this.host.allowed(path) && (this.host.canWrite?.(path) ?? true)
  }
  private extensions(mode: OfficeMode) {
    const kind = this.host.editor
    if (!kind) return filters[mode]
    if (!allowsOperation(kind, mode)) throw Error('当前编辑器不支持此操作')
    if (mode === 'templates') return [...(templateFormats[kind] ?? [])]
    if (mode === 'import') return [editorImports[kind]!]
    return filters[mode]
  }

  private async start(mode: OfficeMode): Promise<OfficeReply> {
    const extensions = this.extensions(mode)
    this.clear()
    const file = this.host.currentPath?.()
    const reply: OfficeReply = { folder: this.folder }
    if (!file) {
      if (mode !== 'import') reply.saveRequired = true
      return reply
    }
    if (!extensions.includes(extension(file))) {
      if (mode !== 'import') reply.message = '当前文件格式不适用于此操作，可以选择其他文件。'
      return reply
    }
    if (!this.host.allowed(file)) throw Error('当前文件不可处理')
    if (await this.host.dirty(file)) {
      reply.saveRequired = true
      return reply
    }
    try {
      reply.current = await this.select(file)
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw e
      reply.saveRequired = true
    }
    return reply
  }

  private ref(id: string) {
    const h = this.handles.get(id)
    if (!h) throw Error('文件引用已过期，请重新选择')
    return h
  }
  private async current(h: Handle) {
    if (
      !this.host.allowed(h.path) ||
      (await version(h.path)) !== h.version ||
      (await this.host.dirty(h.path))
    )
      throw Error(h.name + ' 有新改动或不可读取，请保存并重新预演')
  }
  async select(
    path: string,
    template = false,
    generated = false,
    external?: { name: string; origin: string },
  ) {
    if ((await lstat(path)).isSymbolicLink()) throw Error('请选择原始文件')
    const resolved = await realpath(path)
    if (!this.host.allowed(path) || !this.host.allowed(resolved))
      throw Error('此文件不允许在当前编辑器中处理')
    const v = await version(resolved)
    for (const hit of this.handles.values())
      if (
        hit.path === resolved &&
        hit.version === v &&
        !!hit.template === template &&
        !!hit.generated === generated
      )
        return show(hit)
    const input: Handle = {
      id: randomUUID(),
      name: external?.name ?? basename(resolved),
      origin: external?.origin,
      ext: extension(external?.name ?? resolved),
      path: resolved,
      bytes: Number((await stat(resolved)).size),
      version: v,
      template,
      generated,
    }
    this.handles.set(input.id, input)
    return show(input)
  }
  private async library(create = true) {
    if (!this.host.allowed(this.host.library)) throw Error('模板目录不可用')
    if (create) {
      if (!this.writable(this.host.library)) throw Error('模板目录不可写')
      await mkdir(this.host.library, { recursive: true })
    }
    if ((await lstat(this.host.library)).isSymbolicLink()) throw Error('模板目录异常')
    return this.host.library
  }
  private clear() {
    clearTimeout(this.expiry)
    this.draft = undefined
  }
  close() {
    this.active?.abort()
    this.clear()
    this.handles.clear()
    this.folder = ''
  }
  async request(q: OfficeRequest): Promise<OfficeReply> {
    try {
      if (q.action === 'cancel') {
        this.active?.abort()
        return {}
      }
      if (this.active) throw Error('正在处理上一项操作')
      const controller = (this.active = new AbortController())
      try {
        if (q.action === 'start') return await this.start(q.mode)
        if (q.action === 'folder') {
          const path = await this.host.directory()
          if (path) {
            const folder = await realpath(path)
            if (!this.host.allowed(folder) || !(await stat(folder)).isDirectory())
              throw Error('请选用其他输出文件夹')
            this.folder = folder
          }
          return { folder: this.folder }
        }
        if (q.action === 'pick') {
          const list = this.extensions(q.mode)
          if (!Array.isArray(list)) throw Error('工具类型错误')
          const chosen = await this.host.choose(list, !!q.sample || q.mode === 'split')
          if (chosen.length > 60) throw Error('单次最多处理 60 个文件')
          return { files: await Promise.all(chosen.map((p) => this.select(p))) }
        }
        if (q.action === 'templates') {
          const allowed = this.extensions('templates')
          const dir = await this.library(false).catch((e) => {
            if ((e as NodeJS.ErrnoException).code === 'ENOENT') return undefined
            throw e
          })
          const items = (dir ? await readdir(dir, { withFileTypes: true }) : []).filter(
            (v) => v.isFile() && allowed.includes(extension(v.name)),
          )
          const files: Source[] = []
          for (const file of items) {
            try {
              files.push(await this.select(join(dir!, file.name), true))
            } catch {
              /* an unavailable template cannot block the library */
            }
          }
          for (const entry of (await this.host.extraTemplates?.()) ?? []) {
            if (!allowed.includes(extension(entry.name))) continue
            try {
              files.push(await this.select(entry.path, true, false, entry))
            } catch {
              /* unavailable local templates are skipped */
            }
          }
          return { files, folder: this.folder }
        }
        if (q.action === 'page') {
          const draft = this.draft
          if (!draft || draft.id !== q.id || !Number.isInteger(q.slot)) throw Error('请重新预演')
          const pdf = draft.outputs[q.slot]?.pdf
          if (!pdf || !this.host.allowed(draft.folder)) throw Error('预览不可用')
          return { image: (await this.renderProof(pdf, q.page)).image }
        }
        if (q.action === 'prepare') return await this.prepare(q.plan, controller.signal)
        if (q.action === 'discard') {
          if (this.draft?.id === q.id) this.clear()
          return {}
        }
        if (q.action === 'commit') return await this.commit(q.id, controller.signal)
        const item = this.ref(q.id)
        await this.current(item)
        if (q.action === 'remove') {
          if (!item.template || dirname(item.path) !== (await this.library()))
            throw Error('只能移除库中的模板副本')
          await this.host.trash(item.path)
          this.handles.delete(item.id)
        } else if (q.action === 'reveal') this.host.reveal(item.path)
        else if (
          (q.action === 'open' || q.action === 'print') &&
          item.generated &&
          !item.template
        ) {
          if (q.action === 'print' && item.ext !== 'pdf') throw Error('请选择合订 PDF 打印')
          await this.host.open(item.path, q.action === 'print')
        } else throw Error('请选择已生成的文件')
        return {}
      } finally {
        if (this.active === controller) this.active = undefined
      }
    } catch (e) {
      return { error: errorText(e) }
    }
  }

  private async convert(path: string, to: string, signal: AbortSignal): Promise<Input> {
    const dir = await mkdtemp(join(this.host.scratch, 'bdo-convert-'))
    try {
      const output = join(dir, 'result.' + to)
      const result = await this.host.runner().run(['convert', path, '--to', to, '--out', output], {
        timeoutMs: 240000,
        signal,
        env: {
          GENOFFICE_ALLOWED_ROOTS: [dirname(path), dir].join(delimiter),
          ...(this.host.binary ? { GENOFFICE_APP_BIN: this.host.binary } : {}),
        },
      })
      signal.throwIfAborted()
      if (!result.ok || result.json?.status !== 'ok')
        throw Error(
          result.json?.status === 'error' ? result.json.message : '请检查文件格式或转换组件',
        )
      await version(output)
      return { name: basename(path, extname(path)) + '.' + to, data: await readFile(output) }
    } finally {
      await rm(dir, { recursive: true, force: true, maxRetries: 3 })
    }
  }
  private async input(h: Handle, plan: Plan, signal: AbortSignal): Promise<Input> {
    await this.current(h)
    signal.throwIfAborted()
    const cap = fileCapability(h.name)
    const pdf = plan.mode === 'pdf' || plan.mode === 'print'
    if (h.ext === 'pdf' && pdf && plan.mode !== 'print' && plan.pdfTarget !== 'pdf')
      return this.convert(h.path, plan.pdfTarget ?? 'docx', signal)
    let input: Input
    if (cap.importAdapter) {
      const converted = await convertOfficeImport(h.path, { signal })
      input = {
        name: basename(h.name, extname(h.name)) + '.' + converted.format,
        data: converted.bytes,
      }
    } else input = { name: h.name, data: await readFile(h.path) }
    if (!pdf || h.ext === 'pdf') return input
    if (!cap.importAdapter) return this.convert(h.path, 'pdf', signal)
    const temp = await mkdtemp(join(this.host.scratch, 'bdo-prepare-'))
    try {
      const source = join(temp, clean(input.name))
      await writeFile(source, input.data, { flag: 'wx' })
      return await this.convert(source, 'pdf', signal)
    } finally {
      await rm(temp, { recursive: true, force: true, maxRetries: 3 })
    }
  }
  private async renderProof(data: Uint8Array, index: number) {
    if (!this.host.render) throw Error('预览组件不可用')
    const { PDFDocument } = await import('pdf-lib')
    const pdf = await PDFDocument.load(data, { updateMetadata: false })
    const pages = pdf.getPageCount()
    if (!Number.isInteger(index) || index < 0 || index >= pages) throw Error('预览页码无效')
    const { width, height } = pdf.getPage(index).getSize()
    if (!(width > 0 && height > 0) || !Number.isFinite(width + height) || height / width > 10)
      throw Error('页面比例无法生成缩略图')
    return { pages, image: await this.host.render(data, index, width, height) }
  }
  private async layoutPreview(data: Uint8Array, plan: Plan, row: OfficeRow, signal: AbortSignal) {
    if (!this.host.render) return
    if (plan.mode === 'print') {
      const proof = await this.renderProof(data, 0)
      Object.assign(row, proof, { page: 0 })
      return data
    }
    if (!['word', 'slides'].includes(plan.mode)) return
    const dir = await mkdtemp(join(this.host.scratch, 'bdo-layout-check-'))
    try {
      this.host.progress?.('正在排版和回读 ' + row.name)
      const path = join(dir, plan.mode === 'word' ? 'layout.docx' : 'layout.pptx')
      await writeFile(path, data, { flag: 'wx' })
      const pdf = await this.convert(path, 'pdf', signal)
      const page =
        plan.mode === 'slides'
          ? Math.max(
              0,
              (row.preview?.slice(1) ?? []).findIndex((c) => c[2] === '重排与配色'),
            )
          : 0
      const proof = await this.renderProof(pdf.data, page)
      if (plan.mode === 'slides' && proof.pages !== Number(row.note.split(' ')[0]))
        throw Error('渲染页数与原演示不一致')
      Object.assign(row, proof, { page })
      row.note += '。已渲染 ' + proof.pages + ' 页'
      return pdf.data
    } finally {
      await rm(dir, { recursive: true, force: true, maxRetries: 3 })
    }
  }
  private async prepare(plan: Plan, signal: AbortSignal): Promise<OfficeReply> {
    this.clear()
    const list = this.extensions(plan.mode)
    if (
      !Array.isArray(list) ||
      !Array.isArray(plan.ids) ||
      plan.ids.length < 1 ||
      plan.ids.length > 60 ||
      new Set(plan.ids).size !== plan.ids.length
    )
      throw Error('请选择 1–60 个不同文件')
    if (plan.mode === 'split' && plan.ids.length !== 1) throw Error('一次请拆分一个文件')
    if (plan.mode === 'pdf' && !['pdf', 'docx', 'xlsx', 'pptx'].includes(plan.pdfTarget ?? ''))
      throw Error('请选择转换格式')
    const selected = plan.ids.map((k) => this.ref(k))
    const sample = plan.template ? this.ref(plan.template) : undefined
    if (sample && (!['word', 'slides'].includes(plan.mode) || !list.includes(sample.ext)))
      throw Error('模板与文件类型不匹配')
    if (selected.some((f) => !list.includes(f.ext))) throw Error('所选文件与当前操作不匹配')
    const inLibrary = plan.mode === 'templates' && !selected[0]!.template
    if (selected.some((v) => v.template !== selected[0]!.template))
      throw Error('请分开选择原件和库内模板')
    const outputDir =
      inLibrary && !this.host.previewOnly
        ? await this.library()
        : this.folder || this.host.defaultFolder()
    const folder = await realpath(outputDir)
    if (!this.host.allowed(folder) || !(await stat(folder)).isDirectory())
      throw Error('请选择允许写入的目录')
    if (!this.host.previewOnly && !this.writable(folder)) throw Error('输出位置不可写')
    const draft: Draft = {
      id: randomUUID(),
      rows: [],
      outputs: [],
      sources: [],
      inLibrary,
      expires: 0,
      folder,
    }
    const joined = plan.mode === 'merge' || plan.mode === 'print'
    const groups = joined ? [selected] : selected.map((v) => [v])
    const reference = sample ? await this.input(sample, plan, signal) : undefined
    if (sample) draft.sources.push(sample)
    let total = 0
    for (const batch of groups) {
      signal.throwIfAborted()
      const first = batch[0]!
      const source = batch.length === 1 ? first.name : batch.length + ' 个文件'
      const sourceId = joined ? undefined : first.id
      try {
        const inputs: Input[] = []
        for (const h of batch) {
          signal.throwIfAborted()
          this.host.progress?.('正在读取 ' + h.name)
          const value = await this.input(h, plan, signal)
          total += value.data.byteLength
          if (total > 280 * 1024 * 1024) throw Error('合计文件过大，请分批处理')
          inputs.push(value)
        }
        const results = await this.host.transform({ inputs, plan, reference }, signal)
        signal.throwIfAborted()
        if (!results.length) throw Error('没有可交付的内容')
        for (const h of batch) await this.current(h)
        if (results.reduce((n, r) => n + r.data.byteLength, total) > 512 * 1024 * 1024)
          throw Error('请减少文件数量后重试')
        for (const r of results) {
          const row: OfficeRow = {
            source,
            sourceId,
            library: inLibrary,
            name: clean(inLibrary ? first.name : r.name),
            note: inLibrary ? '将模板副本加入本机模板中心。' + r.note : r.note,
            preview: r.preview,
          }
          if (!row.name || !r.data.byteLength) throw Error('结果校验失败')
          const data = inLibrary ? inputs[0]!.data : r.data
          // Validate the actual bytes the job will publish, including the
          // original template when adding to a library, before any batch write.
          const digest = hash(data)
          await checkOfficeOutput(row.name, data, signal)
          draft.rows.push(row)
          let pdf: Uint8Array | undefined
          if (draft.outputs.length < 3 && total < 200 * 1024 * 1024) {
            try {
              pdf = await this.layoutPreview(data, plan, row, signal)
              if (pdf) {
                row.slot = draft.outputs.length
                total += pdf.byteLength
              }
            } catch (e) {
              signal.throwIfAborted()
              row.note += '。页面预览未完成，请打开副本核对。' + errorText(e)
            }
          }
          draft.outputs.push({ row, data, digest, pdf })
          total += data.byteLength
        }
        draft.sources.push(...batch)
      } catch (e) {
        signal.throwIfAborted()
        draft.rows.push({ source, name: '', error: true, sourceId, note: errorText(e) })
      }
    }
    if (!draft.outputs.length) return { rows: draft.rows }
    signal.throwIfAborted()
    draft.expires = Date.now() + 15 * 60 * 1000
    this.draft = draft
    this.expiry = setTimeout(() => this.clear(), 15 * 60 * 1000)
    this.expiry.unref()
    return { job: draft.id, rows: draft.rows, folder: draft.folder }
  }
  private async commit(id: string, signal: AbortSignal): Promise<OfficeReply> {
    const draft = this.draft
    if (!draft || draft.id !== id || Date.now() > draft.expires)
      throw Error('预演已过期，请重新预演')
    const folder = await realpath(draft.folder)
    if (this.host.previewOnly || folder !== draft.folder || !this.writable(folder))
      throw Error('输出位置已改变')
    for (const h of draft.sources) await this.current(h)
    signal.throwIfAborted()
    this.clear()
    // The transform or the previewer may still hold the buffers. Bind the
    // entire batch to what was inspected before publishing its first file.
    if (draft.outputs.some(({ data, digest }) => hash(data) !== digest))
      throw Error('预演后的内容已发生变化，请重新预演。')
    const temp = await mkdtemp(join(folder, '.office-work-'))
    try {
      for (const { row, data, digest } of draft.outputs) {
        delete row.image
        delete row.pages
        delete row.slot
        try {
          signal.throwIfAborted()
          const ext = extname(row.name)
          const base = basename(row.name, ext)
          this.host.progress?.('正在保存 ' + row.name)
          const stage = join(temp, randomUUID() + ext)
          await writeFile(stage, data, { flag: 'wx' })
          if (hash(await readFile(stage)) !== digest) throw Error('写入后内容不一致')
          for (let n = 0; n < 1000; n++) {
            const name = n ? base + ' (' + n + ')' + ext : row.name
            const target = join(folder, name)
            if (dirname(target) !== folder || !this.writable(target))
              throw Error('文件名或输出位置不允许')
            signal.throwIfAborted()
            try {
              await copyFile(stage, target, constants.COPYFILE_EXCL)
            } catch (e) {
              if ((e as NodeJS.ErrnoException).code === 'EEXIST') continue
              throw e
            }
            this.pendingWrites.set(row, target)
            row.name = name
            const saved = await readFile(target)
            if (hash(saved) !== digest) throw Error('写入后校验未通过，请检查文件')
            row.output = (await this.select(target, draft.inLibrary, true)).id
            if (!draft.inLibrary) this.host.witness?.(target, saved)
            this.pendingWrites.delete(row)
            this.digests.set(row, digest)
            break
          }
          if (!row.output) throw Error('同名文件过多')
        } catch (e) {
          row.error = true
          row.note = signal.aborted ? '已取消，未继续写入' : errorText(e)
        }
      }
      return { rows: draft.rows, folder }
    } finally {
      await rm(temp, { recursive: true, force: true, maxRetries: 4 }).catch(() => {})
    }
  }
}

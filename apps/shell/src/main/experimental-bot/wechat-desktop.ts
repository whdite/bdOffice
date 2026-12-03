import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process'
import { join } from 'node:path'
import { z } from 'zod'
import {
  WECHAT_EXCERPT,
  WECHAT_MAX_PAGE_SIZE,
  WECHAT_PAGE_SIZE,
  type WechatQuery,
} from '../../shared/wechat-observations'
import {
  emptyDesktop,
  type DesktopWechatReader,
  type DesktopWechatSnapshot,
} from './wechat-observation'
import controls from './wechat-visible.ps1?raw'
import ocr from './wechat-window-ocr.ps1?raw'
import captureSource from './wechat-window.cs?raw'
import layoutSource from './wechat-layout.cs?raw'

const row = z.object({
  kind: z.enum(['text', 'attachment']),
  text: z.string().max(WECHAT_EXCERPT),
  truncated: z.boolean(),
})
const method = z.enum(['uia', 'ocr'])
const shape = z.object({
  state: z.enum([
    'not_running',
    'login_required',
    'no_visible_chat',
    'render_only',
    'visible_chat',
    'unavailable',
  ]),
  windows: z.number().int().nonnegative(),
  loginWindows: z.number().int().nonnegative(),
  readableWindows: z.number().int().nonnegative(),
  messages: z
    .array(row.extend({ window: z.string().max(48), conversation: z.string().max(300), method }))
    .max(WECHAT_MAX_PAGE_SIZE),
  frames: z.array(
    z.object({
      surface: z.string().max(100),
      conversation: z.string().min(1).max(300),
      method,
      atEnd: z.boolean().optional(),
      rows: z.array(row.extend({ side: z.enum(['left', 'right', 'unknown']) })).max(20),
    }),
  ),
})
const program = [
  "$script:wxCaptureSource = @'",
  captureSource,
  "'@",
  "$script:wxLayoutSource = @'",
  layoutSource,
  "'@",
  ocr,
  controls,
].join('\n')
const bootstrap =
  '[Console]::InputEncoding=[Text.UTF8Encoding]::new($false); & ([ScriptBlock]::Create([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::In.ReadLine()))))'
const timeout = 9000
type Reply = { finish: (value: DesktopWechatSnapshot) => void; data: string }
type Worker = { child: ChildProcessWithoutNullStreams; reply?: Reply }
const unavailable = (): DesktopWechatSnapshot => ({
  ...emptyDesktop('unavailable'),
  status: { ...emptyDesktop('unavailable').status, checkedAt: Date.now() },
})

/** One bounded, read-only worker for the local Windows session. Its OCR cache
 * contains visible text only and is discarded when hosting stops. */
export class WindowsWechatDesktop implements DesktopWechatReader {
  private worker?: Worker
  private idle?: ReturnType<typeof setTimeout>
  private statusCache?: DesktopWechatSnapshot
  private pending = new Map<string, Promise<DesktopWechatSnapshot>>()
  private tail: Promise<void> = Promise.resolve()
  private generation = 0
  constructor(private readonly onlyPid?: number) {
    if (onlyPid !== undefined && (!Number.isSafeInteger(onlyPid) || onlyPid <= 0))
      throw new Error('invalid_wechat_process_scope')
  }
  capture() {
    return this.request({
      read: true,
      pixels: true,
      frames: true,
      limit: WECHAT_MAX_PAGE_SIZE,
      onlyPid: this.onlyPid,
    })
  }
  async read(query: WechatQuery | null, signal?: AbortSignal): Promise<DesktopWechatSnapshot> {
    signal?.throwIfAborted()
    const statusOnly =
      query === null || !!query.account || query.before !== undefined || query.since !== undefined
    if (
      statusOnly &&
      this.statusCache?.status.checkedAt &&
      Date.now() - this.statusCache.status.checkedAt < 5000
    )
      return this.statusCache
    const result = await this.request({
      read: !statusOnly,
      pixels: !statusOnly,
      limit: query?.limit ?? WECHAT_PAGE_SIZE,
      conversation: statusOnly ? undefined : query?.conversation,
      query: statusOnly ? undefined : query?.query,
      onlyPid: this.onlyPid,
    })
    signal?.throwIfAborted()
    return result
  }
  private request(input: Record<string, unknown>): Promise<DesktopWechatSnapshot> {
    if (process.platform !== 'win32') return Promise.resolve(emptyDesktop('unsupported'))
    const key = JSON.stringify(input),
      cached = this.pending.get(key)
    if (cached) return cached
    const generation = this.generation,
      at = Date.now()
    const op = this.tail
      .then(async () => {
        if (generation !== this.generation) return emptyDesktop()
        if (Date.now() - at > timeout) return unavailable()
        const value = await this.probe(key)
        if (generation !== this.generation) return emptyDesktop()
        this.statusCache = { status: value.status, messages: [] }
        return value
      })
      .finally(() => {
        if (this.pending.get(key) === op) this.pending.delete(key)
      })
    this.pending.set(key, op)
    this.tail = op.then(
      () => {},
      () => {},
    )
    return op
  }
  private shutdown(worker: Worker) {
    if (this.worker === worker) this.worker = undefined
    worker.reply?.finish(unavailable())
    if (!worker.child.killed) worker.child.kill()
  }
  private open(): Worker {
    if (this.worker) return this.worker
    const exe = join(
      process.env.SystemRoot ?? 'C:\\Windows',
      'System32',
      'WindowsPowerShell',
      'v1.0',
      'powershell.exe',
    )
    const child = spawn(
      exe,
      ['-NoLogo', '-NoProfile', '-NonInteractive', '-STA', '-Command', bootstrap],
      { shell: false, windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] },
    )
    const worker: Worker = { child }
    this.worker = worker
    child.stderr.resume() // Native diagnostics may include an accessibility label.
    child.once('close', () => this.shutdown(worker))
    child.on('error', () => this.shutdown(worker))
    child.stdin.on('error', () => this.shutdown(worker))
    child.stdout.setEncoding('utf8')
    child.stdout.on('data', (chunk: string) => {
      const reply = worker.reply
      if (!reply) return
      reply.data += chunk
      if (reply.data.length > 1024 * 1024) {
        this.shutdown(worker)
        return
      }
      if (!reply.data.endsWith('\n')) return
      try {
        const { messages, frames, ...status } = shape.parse(JSON.parse(reply.data.trim()))
        reply.finish({ status: { ...status, checkedAt: Date.now() }, messages, frames })
      } catch {
        this.shutdown(worker)
      }
    })
    child.stdin.write(Buffer.from(program, 'utf8').toString('base64') + '\n')
    return worker
  }
  private probe(line: string): Promise<DesktopWechatSnapshot> {
    clearTimeout(this.idle)
    return new Promise((resolve) => {
      let worker: Worker
      try {
        worker = this.open()
      } catch {
        resolve(unavailable())
        return
      }
      const timer = setTimeout(() => this.shutdown(worker), timeout)
      timer.unref?.()
      worker.reply = {
        data: '',
        finish: (value) => {
          clearTimeout(timer)
          worker.reply = undefined
          if (this.worker === worker) {
            this.idle = setTimeout(() => this.shutdown(worker), 30_000)
            this.idle.unref?.()
          }
          resolve(value)
        },
      }
      worker.child.stdin.write(line + '\n')
    })
  }
  stop() {
    this.generation++
    this.pending.clear()
    this.tail = Promise.resolve()
    this.statusCache = undefined
    clearTimeout(this.idle)
    if (this.worker) this.shutdown(this.worker)
  }
}

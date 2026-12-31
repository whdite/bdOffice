import { spawn, type ChildProcess } from 'node:child_process'
import { isAbsolute } from 'node:path'

export const MAX_BYTES = 64 * 1024 * 1024
export const MAX_BATCH = 64
const PROTOCOL = 1
const MAX_FRAME = 32 * 1024
const MAX_REQUESTS = 12

export type Unavailable =
  'closed' | 'overloaded' | 'unavailable' | 'protocol' | 'timeout' | 'cancelled'

export class OfficeWorkerError extends Error {
  constructor(readonly reason: Unavailable) {
    super('Office core ' + reason)
  }
}

/** Host-only source. The worker receives only the existing length header
 * and its bytes. The next read waits until stdin has released the buffer. */
export interface ChunkSource {
  readonly byteLength: number
  read(target: Buffer, offset: number): Promise<number>
}
type Payload = Uint8Array | ChunkSource
export const TRANSFER_BLOCK = 512 * 1024

type Request = {
  body: object
  bytes?: Payload | undefined
  signal?: AbortSignal | undefined
  timer: ReturnType<typeof setTimeout>
  abort: () => void
  resolve: (value: unknown) => void
  reject: (error: OfficeWorkerError) => void
}

export type SpawnOfficeWorker = (executable: string) => ChildProcess

function launch(executable: string): ChildProcess {
  const env: NodeJS.ProcessEnv = {}
  for (const name of ['SystemRoot', 'WINDIR', 'TEMP', 'TMP', 'TMPDIR', 'LANG', 'LC_ALL']) {
    if (process.env[name]) env[name] = process.env[name]
  }
  return spawn(executable, ['--office-core'], {
    env,
    windowsHide: true,
    shell: false,
    stdio: ['pipe', 'pipe', 'ignore'],
  })
}

interface Worker {
  child: ChildProcess
  ready: boolean
  lineWindows?: boolean
  buffer: Buffer
  pendingId?: number | undefined
  transferring?: boolean
}

export function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === 'object' && !Array.isArray(v)
}

/** One request at a time per lane. A partial frame, stale response, timeout
 * or running cancellation invalidates the channel, never a workbook session.
 * The entire queue, including requests waiting for a handshake, is bounded. */
export class OfficeChannel {
  private worker: Worker | undefined
  private queue: Request[] = []
  private current: Request | undefined
  private heldBytes = 0
  private closed = false
  private idle?: ReturnType<typeof setTimeout>
  private counter = 0
  private retryAfter = 0

  constructor(
    private readonly exe: string,
    private readonly options: {
      timeoutMs: number
      idleMs?: number | undefined
      restartDelayMs?: number | undefined
      spawn?: SpawnOfficeWorker | undefined
    },
  ) {}

  request(body: object, bytes?: Payload, signal?: AbortSignal): Promise<unknown> {
    if (this.closed) return Promise.reject(new OfficeWorkerError('closed'))
    if (signal?.aborted) return Promise.reject(new OfficeWorkerError('cancelled'))
    if (!isAbsolute(this.exe) || Date.now() < this.retryAfter)
      return Promise.reject(new OfficeWorkerError('unavailable'))
    if (
      this.queue.length + Number(!!this.current) >= MAX_REQUESTS ||
      this.heldBytes + (bytes?.byteLength ?? 0) > MAX_BYTES
    )
      return Promise.reject(new OfficeWorkerError('overloaded'))
    return new Promise((resolve, reject) => {
      const req: Request = {
        body,
        bytes,
        signal,
        resolve,
        reject,
        timer: setTimeout(() => this.cancel(req, 'timeout'), this.options.timeoutMs),
        abort: () => this.cancel(req, 'cancelled'),
      }
      this.heldBytes += bytes?.byteLength ?? 0
      signal?.addEventListener('abort', req.abort, { once: true })
      this.queue.push(req)
      this.pump()
    })
  }

  private finish(r: Request, reason?: Unavailable, value?: unknown) {
    clearTimeout(r.timer)
    r.signal?.removeEventListener('abort', r.abort)
    this.heldBytes -= r.bytes?.byteLength ?? 0
    if (reason) r.reject(new OfficeWorkerError(reason))
    else r.resolve(value)
  }

  private cancel(req: Request, reason: Unavailable) {
    if (this.current === req) {
      // A stalled worker is a lane failure. Retrying it for every item in a
      // batch would turn one timeout into minutes of blocked user actions.
      // A user's abort, on the other hand, only cancels that request.
      if (reason === 'timeout') return this.fail(reason)
      this.disconnect()
      this.current = undefined
      this.finish(req, reason)
      this.pump()
    } else {
      const i = this.queue.indexOf(req)
      if (i >= 0) {
        this.queue.splice(i, 1)
        this.finish(req, reason)
      }
    }
  }

  private disconnect() {
    clearTimeout(this.idle)
    const w = this.worker
    this.worker = undefined
    if (!w) return
    w.child.stdin?.destroy()
    w.child.stdout?.destroy()
    if (w.child.exitCode === null && !w.child.killed) {
      try {
        w.child.kill()
      } catch {
        /* already exited */
      }
    }
  }

  private fail(reason: Unavailable) {
    this.disconnect()
    this.retryAfter = Date.now() + (this.options.restartDelayMs ?? 30000)
    const pending = this.queue
    this.queue = []
    if (this.current) pending.unshift(this.current)
    this.current = undefined
    for (const req of pending) this.finish(req, reason)
  }

  close() {
    if (this.closed) return
    this.closed = true
    this.fail('closed')
  }

  private pump() {
    if (this.closed || this.current) return
    clearTimeout(this.idle)
    const req = this.queue.shift()
    if (!req) {
      if (this.worker) {
        this.idle = setTimeout(() => this.disconnect(), this.options.idleMs ?? 15000)
        this.idle.unref?.()
      }
      return
    }
    this.current = req
    if (this.worker?.ready) {
      this.send(this.worker, req.body, req.bytes)
      return
    }
    let child: ChildProcess
    try {
      child = (this.options.spawn ?? launch)(this.exe)
    } catch {
      return this.fail('unavailable')
    }
    const w: Worker = { child, ready: false, buffer: Buffer.alloc(0) }
    this.worker = w
    const onExit = () => {
      if (this.worker !== w) return
      if (!this.current) {
        this.disconnect()
        return
      }
      this.fail('unavailable')
    }
    child.on('error', onExit)
    child.once('exit', onExit)
    child.once('close', onExit)
    if (!child.stdin || !child.stdout) return this.fail('unavailable')
    child.stdin.on('error', onExit)
    child.stdout.on('error', onExit)
    child.stdout.once('end', onExit)
    child.stdout.on('data', (chunk: Buffer) => {
      if (this.worker === w) this.receive(w, chunk)
    })
    this.send(w, { op: 'hello' })
  }

  private send(w: Worker, body: object, bytes?: Payload) {
    if (w.ready && !w.lineWindows && isObject(body) && body.op === 'lines') {
      const current = this.current!
      this.current = undefined
      this.finish(current, 'unavailable')
      this.pump()
      return
    }
    try {
      const id = (this.counter = this.counter >= 0xffffffff ? 1 : this.counter + 1)
      const header = JSON.stringify({ version: PROTOCOL, id, body }) + '\n'
      if (Buffer.byteLength(header) > MAX_FRAME) return this.fail('protocol')
      w.pendingId = id
      w.transferring = !!bytes?.byteLength
      w.child.stdin!.write(header)
      if (!bytes?.byteLength || this.worker !== w) return
      if (bytes instanceof Uint8Array) {
        w.transferring = false
        w.child.stdin!.write(bytes)
      } else void this.transfer(w, id, bytes)
    } catch {
      this.fail('unavailable')
    }
  }

  private async transfer(w: Worker, id: number, source: ChunkSource) {
    const active = () => this.worker === w && w.pendingId === id
    try {
      const scratch = Buffer.allocUnsafe(Math.min(source.byteLength, TRANSFER_BLOCK))
      for (let offset = 0; offset < source.byteLength;) {
        const target = scratch.subarray(0, Math.min(scratch.length, source.byteLength - offset))
        const n = await source.read(target, offset)
        // Cancellation may have torn down this lane while the file read
        // was pending. Never feed the next frame or a replacement worker.
        if (!active()) return
        if (!Number.isSafeInteger(n) || n <= 0 || n > target.length) return this.fail('unavailable')
        offset += n
        if (offset === source.byteLength) w.transferring = false
        await new Promise<void>((resolve, reject) => {
          w.child.stdin!.write(target.subarray(0, n), (error) =>
            error ? reject(error) : resolve(),
          )
        })
        if (!active()) return
      }
    } catch {
      if (active()) this.fail('unavailable')
    }
  }

  private receive(w: Worker, chunk: Buffer) {
    if (
      !this.current ||
      w.transferring ||
      w.pendingId === undefined ||
      chunk.length + w.buffer.length > MAX_FRAME
    )
      return this.fail('protocol')
    const buffer = w.buffer.length ? Buffer.concat([w.buffer, chunk]) : chunk
    const split = buffer.indexOf(10)
    if (split === -1) {
      w.buffer = buffer
      return
    }
    // We never pipeline. Additional bytes cannot be a response to a future request.
    if (split !== buffer.length - 1) return this.fail('protocol')
    w.buffer = Buffer.alloc(0)
    let reply: unknown
    try {
      reply = JSON.parse(buffer.subarray(0, split).toString('utf8'))
    } catch {
      return this.fail('protocol')
    }
    if (
      !isObject(reply) ||
      reply.version !== PROTOCOL ||
      reply.id !== w.pendingId ||
      reply.ok !== true ||
      !Object.hasOwn(reply, 'data')
    )
      return this.fail('protocol')
    w.pendingId = undefined
    if (!w.ready) {
      const hello = reply.data
      if (
        !isObject(hello) ||
        hello.service !== 'bigdog-office-core' ||
        hello.maxBytes !== MAX_BYTES ||
        hello.maxBatch !== MAX_BATCH ||
        !Array.isArray(hello.capabilities) ||
        !['inspect', 'decide'].every((cap) => (hello.capabilities as unknown[]).includes(cap))
      )
        return this.fail('protocol')
      w.lineWindows = hello.capabilities.includes('lines')
      w.ready = true
      this.send(w, this.current.body, this.current.bytes)
      return
    }
    const current = this.current
    this.current = undefined
    this.finish(current, undefined, reply.data)
    this.pump()
  }
}

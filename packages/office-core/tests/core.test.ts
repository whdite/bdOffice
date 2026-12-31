import { EventEmitter } from 'node:events'
import { PassThrough } from 'node:stream'
import { resolve } from 'node:path'
import type { ChildProcess } from 'node:child_process'
import { afterEach, expect, it, vi } from 'vitest'
import { OfficeChannel, OfficeWorkerError, TRANSFER_BLOCK } from '../src/channel'
import {
  checkOfficeOutput,
  coreMode,
  currentOfficeCore,
  installDesktopCore,
  MAX_BATCH,
  MAX_BYTES,
  officeFormat,
  OfficeCore,
  OfficeInspectionError,
  withOfficeCore,
  type Probe,
} from '../src'

const exe = resolve('test-core')
const hello = {
  service: 'bigdog-office-core',
  maxBytes: MAX_BYTES,
  maxBatch: MAX_BATCH,
  capabilities: ['decide', 'inspect'],
}
const testProbe: Probe = { kind: 'recovery', input: 'edit' }
const clean = { status: 'checked', parts: 3 }
const invalid = {
  status: 'invalid',
  parts: 5,
  issues: [{ code: 'missing_target', entry: 4, line: null }],
}
class ProcessStub extends EventEmitter {
  stdin = new PassThrough()
  stdout = new PassThrough()
  exitCode = null
  killed = false
  bytes: Buffer[] = []
  constructor() {
    super()
    this.stdin.on('data', (value: Buffer) => this.bytes.push(value))
  }
  launch = () => this as unknown as ChildProcess
  kill() {
    this.killed = true
    return true
  }
  send(id: number, data: unknown) {
    this.stdout.write(JSON.stringify({ id, data, ok: true, version: 1 }) + '\n')
  }
  hello() {
    this.send(1, hello)
  }
}

const clients = new Set<{ close(): void }>()
const use = <T extends { close(): void }>(x: T) => {
  clients.add(x)
  return x
}
afterEach(() => {
  for (const c of clients) c.close()
  clients.clear()
  vi.useRealTimers()
})

it('starts on demand, frames raw bytes separately and redacts all fields except projected policy inputs', async () => {
  const a = new ProcessStub(),
    b = new ProcessStub()
  const spawn = vi.fn().mockImplementationOnce(a.launch).mockImplementationOnce(b.launch)
  const core = use(new OfficeCore({ executable: exe, spawn }))
  expect(spawn).not.toHaveBeenCalled()
  const bytes = Buffer.from('not-json\n{"private":"never appear in a header"}')
  const res = core.inspect('pptx', bytes)
  expect(a.bytes).toHaveLength(1)
  expect(JSON.parse(a.bytes[0]!.toString()).body).toEqual({ op: 'hello' })
  a.hello()
  expect(JSON.parse(a.bytes[1]!.toString()).body).toEqual({
    op: 'inspect',
    format: 'pptx',
    length: bytes.length,
  })
  expect(a.bytes[2]).toEqual(bytes)
  const input = {
    recovery: 'verify_effect' as const,
    changed: false,
    complete: false,
    isError: true,
    denied: false,
    output: 'private customer document',
    token: 'SECRET',
    identity: 'PRIVATE',
  }
  const ps = core.decide([{ kind: 'effect', input }])
  b.hello()
  expect(JSON.parse(b.bytes[1]!.toString()).body.items[0].input).toEqual({
    recovery: input.recovery,
    changed: false,
    complete: false,
    isError: true,
    denied: false,
  })
  expect(Buffer.concat(b.bytes).toString()).not.toMatch(/private|SECRET/i)
  // A slow or failed verifier cannot starve the scheduler.
  b.send(2, [{ kind: 'effect', value: 'unknown', text: 'SECRET' }])
  await expect(ps).resolves.toEqual([{ kind: 'effect', value: 'unknown' }])
  a.send(2, clean)
  await expect(res).resolves.toEqual(clean)
})

it('coalesces shadow decisions and makes mismatches visible without executing a task', async () => {
  const worker = new ProcessStub()
  const observer = vi.fn(() => {
    throw new Error('monitor disconnected')
  })
  const core = use(
    new OfficeCore({ executable: exe, spawn: worker.launch, onDiagnostic: observer }),
  )
  core.compare(testProbe, 'verify_effect')
  core.compare(testProbe, 'user_reconcile')
  const end = core.flush()
  worker.hello()
  expect(JSON.parse(worker.bytes[1]!.toString()).body.items).toHaveLength(2)
  worker.send(2, [
    { kind: 'recovery', value: 'verify_effect' },
    { kind: 'recovery', value: 'verify_effect' },
  ])
  await end
  expect(observer).toHaveBeenCalledExactlyOnceWith({
    kind: 'policy',
    rule: 'recovery',
    code: 'mismatch',
  })
  expect(core.counters()).toMatchObject({ matched: 1, mismatch: 1 })
  core.compare({ kind: 'recovery', input: 'secret' as never }, 'repeat_read')
  await core.flush()
  expect(core.counters().unavailable).toBe(1)
  expect(worker.bytes.length).toBe(2)
})

it('honors cancellation before sending, while queued and after the first frame', async () => {
  const a = new ProcessStub(),
    b = new ProcessStub()
  const spawn = vi.fn().mockImplementationOnce(a.launch).mockImplementationOnce(b.launch)
  const c = use(new OfficeChannel(exe, { spawn, timeoutMs: 1000 }))
  const x = new AbortController(),
    y = new AbortController()
  await expect(c.request({}, undefined, AbortSignal.abort())).rejects.toMatchObject({
    reason: 'cancelled',
  })
  expect(spawn).not.toHaveBeenCalled()
  const first = c.request({}, undefined, x.signal)
  const second = c.request({}, undefined, y.signal)
  const third = c.request({})
  a.hello()
  y.abort()
  await expect(second).rejects.toMatchObject({ reason: 'cancelled' })
  expect(a.killed).toBe(false)
  x.abort()
  await expect(first).rejects.toMatchObject({ reason: 'cancelled' })
  expect(a.killed).toBe(true)
  expect(spawn).toHaveBeenCalledTimes(2)
  a.emit('exit', 1)
  b.send(3, hello)
  b.send(4, 'ok')
  await expect(third).resolves.toBe('ok')
})

it('bounds pending work and rejects every waiter on shutdown', async () => {
  const a = new ProcessStub()
  const c = use(new OfficeChannel(exe, { spawn: a.launch, timeoutMs: 1000 }))
  const results = Promise.allSettled(Array.from({ length: 12 }, () => c.request({})))
  await expect(c.request({})).rejects.toMatchObject({ reason: 'overloaded' })
  c.close()
  c.close()
  expect(
    (await results).every((r) => r.status === 'rejected' && r.reason.reason === 'closed'),
  ).toBe(true)
  await expect(c.request({})).rejects.toMatchObject({ reason: 'closed' })
})

it('never writes a document into an old workbook protocol or a mismatched worker', async () => {
  const a = new ProcessStub()
  const core = use(new OfficeCore({ executable: exe, spawn: a.launch, mode: 'guard' }))
  const res = core.beforePublish('A.POTX', Buffer.from('body'))
  a.send(1, { ...hello, service: 'old-sidecar' })
  await expect(res).rejects.toMatchObject({
    effect: 'not_applied',
    report: { status: 'inconclusive', reason: 'protocol' },
  })
  expect(a.bytes.length).toBe(1)
  expect(a.killed).toBe(true)
  await expect(core.inspect('xlsx', Buffer.alloc(1))).resolves.toEqual({
    status: 'inconclusive',
    reason: 'unavailable',
  })
})

it.each(['frame', 'id', 'version', 'error', 'bad JSON', 'extra reply', 'exit', 'pipe'])(
  'fails closed on %s',
  async (reason) => {
    const a = new ProcessStub()
    const c = use(new OfficeChannel(exe, { spawn: a.launch, timeoutMs: 1000 }))
    const active = c.request({ op: 'one' })
    const queued = c.request({ op: 'two' })
    const both = Promise.allSettled([active, queued])
    a.hello()
    if (reason === 'frame') a.stdout.write('q'.repeat(33000))
    if (reason === 'id') a.send(9, clean)
    if (reason === 'version') a.stdout.write('{"version":2,"id":2,"data":true,"ok":true}\n')
    if (reason === 'error') a.stdout.write('{"version":1,"id":2,"data":true,"ok":false}\n')
    if (reason === 'bad JSON') a.stdout.write('bad\n')
    if (reason === 'extra reply') a.stdout.write('{"version":1,"id":2,"data":true,"ok":true}\n{}\n')
    if (reason === 'exit') a.emit('exit', 1)
    if (reason === 'pipe') a.stdin.emit('error', new Error('SECRET'))
    for (const result of await both) {
      expect(result.status).toBe('rejected')
      if (result.status === 'rejected') {
        expect(result.reason).toBeInstanceOf(OfficeWorkerError)
        expect(result.reason.message).not.toContain('SECRET')
      }
    }
    expect(a.killed).toBe(true)
  },
)

it('parses a split reply and closes the idle child', async () => {
  vi.useFakeTimers()
  const a = new ProcessStub()
  const core = use(new OfficeCore({ executable: exe, spawn: a.launch, idleMs: 100 }))
  const promise = core.inspect('docx', Buffer.from('data'))
  a.hello()
  a.stdout.write('{"version":1,"id":2,')
  a.stdout.write('"ok":true,"data":{"status":"checked","parts":3}}\n')
  expect(await promise).toEqual(clean)
  expect(a.killed).toBe(false)
  await vi.advanceTimersByTimeAsync(102)
  expect(a.killed).toBe(true)
})

it('cools down one stalled lane for the whole batch, then allows one new handshake', async () => {
  vi.useFakeTimers()
  const stalled = new ProcessStub(),
    next = new ProcessStub()
  const spawn = vi.fn().mockImplementationOnce(stalled.launch).mockImplementationOnce(next.launch)
  const core = use(new OfficeCore({ executable: exe, spawn, timeoutMs: 20, restartDelayMs: 100 }))
  const batch = Promise.all(Array.from({ length: 12 }, () => core.inspect('xlsx', Buffer.of(1))))
  await vi.advanceTimersByTimeAsync(21)
  for (const result of await batch)
    expect(result).toEqual({ status: 'inconclusive', reason: 'timeout' })
  expect(stalled.killed).toBe(true)
  await expect(core.inspect('xlsx', Buffer.of(2))).resolves.toEqual({
    status: 'inconclusive',
    reason: 'unavailable',
  })
  expect(spawn).toHaveBeenCalledTimes(1)
  await vi.advanceTimersByTimeAsync(100)
  const retry = core.inspect('xlsx', Buffer.of(3))
  stalled.emit('exit', 1)
  next.send(2, hello)
  next.send(3, clean)
  await expect(retry).resolves.toEqual(clean)
  expect(spawn).toHaveBeenCalledTimes(2)
})

it('times out a stalled reader and never downgrades to a positive verdict', async () => {
  vi.useFakeTimers()
  const worker = new ProcessStub()
  const c = use(new OfficeCore({ executable: exe, spawn: worker.launch, timeoutMs: 30 }))
  const result = c.inspect('xlsx', new Uint8Array())
  await vi.advanceTimersByTimeAsync(45)
  await expect(result).resolves.toEqual({ status: 'inconclusive', reason: 'timeout' })
  expect(worker.killed).toBe(true)
})

it.each([
  null,
  { status: 'checked', parts: 0 },
  { ...clean, issues: [{ code: 'invalid_xml' }] },
  { status: 'invalid', parts: 3, issues: [] },
  { status: 'invalid', parts: 3, issues: [{ code: 'PRIVATE', entry: 4, line: 1 }] },
])('rejects untrusted structured replies', async (data) => {
  const worker = new ProcessStub()
  const core = use(new OfficeCore({ executable: exe, spawn: worker.launch }))
  const result = core.inspect('pptx', Buffer.from('x'))
  worker.hello()
  worker.send(2, data)
  await expect(result).resolves.toEqual({ status: 'inconclusive', reason: 'protocol' })
})

it('separates opt-in blocking from observation and does not expose filenames', async () => {
  for (const mode of ['observe', 'guard'] as const) {
    const a = new ProcessStub()
    const notify = vi.fn()
    const core = use(
      new OfficeCore({ executable: exe, spawn: a.launch, mode, onDiagnostic: notify }),
    )
    const result = withOfficeCore(core, () =>
      checkOfficeOutput('private.docx', Buffer.from('SECRET')),
    )
    a.hello()
    a.send(2, invalid)
    if (mode === 'guard') await expect(result).rejects.toBeInstanceOf(OfficeInspectionError)
    else await expect(result).resolves.toBeUndefined()
    expect(notify).toHaveBeenCalledExactlyOnceWith({
      kind: 'package',
      format: 'docx',
      code: 'missing_target',
    })
    expect(core.counters().invalid).toBe(1)
  }
})

it('supports per-invocation scopes and does nothing when turned off', async () => {
  const spawn = vi.fn()
  const disabled = use(new OfficeCore({ executable: exe, spawn, mode: 'off' }))
  const desktop = use(new OfficeCore({ executable: null }))
  const stop = installDesktopCore(desktop)
  try {
    await withOfficeCore(disabled, async () => {
      disabled.compare(testProbe, 'verify_effect')
      await checkOfficeOutput('example.xlsx', Buffer.from('x'))
      expect(currentOfficeCore()).toBe(disabled)
    })
    expect(currentOfficeCore()).toBe(desktop)
    expect(spawn).not.toHaveBeenCalled()
  } finally {
    stop()
  }
  expect(currentOfficeCore()).toBeUndefined()
  expect(coreMode({ BDO_OFFICE_CORE: 'off' })).toBe('off')
  expect(coreMode({ BDO_OFFICE_CORE: 'guard' })).toBe('guard')
  expect(coreMode({ BDO_OFFICE_CORE: 'typo' })).toBe('observe')
  expect(officeFormat('C:/A.xltx')).toBe('xlsx')
  expect(officeFormat('test.dotx')).toBe('docx')
  expect(officeFormat('test.docx.tmp')).toBeUndefined()
})

it('streams staged packages in bounded blocks and waits before recycling the block', async () => {
  const worker = new ProcessStub()
  const lane = use(new OfficeChannel(exe, { spawn: worker.launch, timeoutMs: 5000 }))
  const length = TRANSFER_BLOCK * 3 + 75
  const seen: Buffer[] = []
  const backing = new Set<ArrayBufferLike>()
  worker.stdin.on('data', (data: Buffer) => {
    if (data[0] !== 123) seen.push(Buffer.from(data))
  })
  const result = lane.request(
    { op: 'inspect', format: 'xlsx', length },
    {
      byteLength: length,
      async read(target, offset) {
        backing.add(target.buffer)
        expect(target.length).toBeLessThanOrEqual(TRANSFER_BLOCK)
        expect(seen.length).toBe(offset / TRANSFER_BLOCK)
        target.fill(1 + offset / TRANSFER_BLOCK)
        return target.length
      },
    },
  )
  worker.hello()
  await vi.waitFor(() => expect(seen.length).toBe(4))
  expect(seen.map((b) => b.length)).toEqual([TRANSFER_BLOCK, TRANSFER_BLOCK, TRANSFER_BLOCK, 75])
  expect(seen.map((b) => b[0])).toEqual([1, 2, 3, 4])
  expect(backing.size).toBe(1)
  worker.send(2, clean)
  expect(await result).toEqual(clean)
})

it('rejects early replies and truncated transfers without releasing unchecked output', async () => {
  for (const early of [true, false]) {
    const worker = new ProcessStub()
    const lane = use(new OfficeChannel(exe, { spawn: worker.launch, timeoutMs: 5000 }))
    const response = lane.request(
      { op: 'inspect', format: 'docx', length: 13 },
      {
        byteLength: 13,
        async read() {
          return 0
        },
      },
    )
    worker.hello()
    if (early) worker.send(2, clean)
    await expect(response).rejects.toMatchObject({ reason: early ? 'protocol' : 'unavailable' })
    expect(worker.killed).toBe(true)
  }
})

it('never delivers a late file read to a replacement worker after cancellation', async () => {
  const a = new ProcessStub(),
    b = new ProcessStub()
  const lane = use(
    new OfficeChannel(exe, {
      spawn: vi.fn().mockImplementationOnce(a.launch).mockImplementationOnce(b.launch),
      timeoutMs: 5000,
    }),
  )
  let resume!: (size: number) => void
  const ac = new AbortController()
  const first = lane.request(
    { op: 'inspect', format: 'docx', length: 9 },
    {
      byteLength: 9,
      read: (target) => {
        target.fill(91)
        return new Promise<number>((resolve) => {
          resume = resolve
        })
      },
    },
    ac.signal,
  )
  a.hello()
  const second = lane.request({ op: 'inspect', format: 'docx', length: 1 }, Buffer.from('B'))
  ac.abort()
  await expect(first).rejects.toMatchObject({ reason: 'cancelled' })
  expect(a.killed).toBe(true)
  b.send(3, hello)
  resume(9)
  await Promise.resolve()
  expect(b.bytes.map((v) => v.toString()).at(-1)).toBe('B')
  b.send(4, clean)
  expect(await second).toEqual(clean)
})

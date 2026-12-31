import { localWindow, nativeWindow, LineRangeError, type WindowResult } from './line-window'
export { LineRangeError } from './line-window'
import { AsyncLocalStorage } from 'node:async_hooks'
import { open } from 'node:fs/promises'
import { extname, isAbsolute } from 'node:path'
import { watchFileRevision, OfficeRevisionError } from './revision'
export { watchFileRevision, OfficeRevisionError } from './revision'
import {
  MAX_BATCH,
  MAX_BYTES,
  OfficeChannel,
  OfficeWorkerError,
  TRANSFER_BLOCK,
  type ChunkSource,
  type SpawnOfficeWorker,
} from './channel'
import {
  decisions,
  inspection,
  project,
  type Probe,
  type Decision,
  type OfficeFormat,
  type Inspection,
} from './protocol'

export type {
  Action,
  Capability,
  Decision,
  Effect,
  EffectInput,
  Finding,
  Inspection,
  OfficeFormat,
  Probe,
  QueueState,
  Recovery,
} from './protocol'
export { MAX_BATCH, MAX_BYTES, OfficeWorkerError } from './channel'
export {
  isOfficePerformanceMode,
  officePerformanceMode,
  officeResources,
  setOfficePerformanceMode,
  type OfficePerformanceMode,
  type OfficeResources,
} from './resources'
export type CoreMode = 'off' | 'observe' | 'guard'
export function coreMode(env: NodeJS.ProcessEnv = process.env): CoreMode {
  const value = env.BDO_OFFICE_CORE
  return value === 'off' || value === 'guard' ? value : 'observe'
}

export function officeFormat(filename: string): OfficeFormat | undefined {
  switch (extname(filename).toLowerCase()) {
    case '.docx':
    case '.dotx':
      return 'docx'
    case '.xlsx':
    case '.xltx':
      return 'xlsx'
    case '.pptx':
    case '.potx':
      return 'pptx'
    default:
      return undefined
  }
}

export class OfficeInspectionError extends Error {
  readonly effect = 'not_applied'
  constructor(readonly report: Exclude<Inspection, { status: 'checked' }>) {
    const code = report.status === 'invalid' ? report.issues[0]?.code : report.reason
    super(
      'Office package ' +
        (report.status === 'invalid' ? 'validation failed' : 'could not be verified') +
        ' (' +
        code +
        '). Not written.',
    )
    this.name = 'OfficeInspectionError'
  }
}

export interface CoreOptions {
  executable: string | null
  mode?: CoreMode
  idleMs?: number
  timeoutMs?: number
  restartDelayMs?: number
  spawn?: SpawnOfficeWorker
  /** Diagnostics remain local. Only stable categories may reach this hook. */
  onDiagnostic?: (event: Diagnostic) => void
}
type Diagnostic =
  | { kind: 'package'; format: OfficeFormat; code: string }
  | { kind: 'policy'; rule: Probe['kind']; code: 'unavailable' | 'mismatch' }

type Comparison = { probe: Probe; expected: Decision['value'] }

/** Keep only one transfer block in the host for large, already-staged
 * packages. Pass an open handle to the local reader, never a path to Rust. */
async function inspectStage(
  path: string,
  reserve: (size: number) => void,
  check: () => Promise<void>,
  inspect: (payload: Uint8Array | ChunkSource) => Promise<Inspection>,
): Promise<Inspection> {
  const file = await open(path, 'r')
  try {
    const info = await file.stat({ bigint: true })
    if (!info.isFile() || info.size > BigInt(MAX_BYTES))
      return { status: 'inconclusive', reason: 'size_limit' }
    const size = Number(info.size)
    reserve(size)
    await check()
    let payload: Uint8Array | ChunkSource
    if (size > TRANSFER_BLOCK) {
      payload = {
        byteLength: size,
        async read(target, offset) {
          return (await file.read(target, 0, target.length, offset)).bytesRead
        },
      }
    } else {
      const bytes = Buffer.allocUnsafe(size)
      let offset = 0
      while (offset < size) {
        const { bytesRead } = await file.read(bytes, offset, size - offset, offset)
        if (!bytesRead) throw new OfficeRevisionError()
        offset += bytesRead
      }
      payload = bytes
    }
    const result = await inspect(payload)
    const after = await file.stat({ bigint: true })
    if (
      after.size !== info.size ||
      after.ctimeNs !== info.ctimeNs ||
      after.mtimeNs !== info.mtimeNs
    )
      throw new OfficeRevisionError()
    return result
  } finally {
    await file.close()
  }
}

/** Stateless workers run independently from the live spreadsheet process.
 * No worker can grant an approval, write a file or acquire a task lease. */
export class OfficeCore {
  readonly mode: CoreMode
  private readonly validation: OfficeChannel
  private readonly policies: OfficeChannel
  private readonly totals = {
    nativeReads: 0,
    fallbackReads: 0,
    checked: 0,
    invalid: 0,
    inconclusive: 0,
    matched: 0,
    mismatch: 0,
    unavailable: 0,
  }
  private comparisons: Comparison[] = []
  private pending = new Set<Promise<void>>()
  private stagedBytes = 0
  private closed = false

  constructor(private readonly options: CoreOptions) {
    this.mode = options.mode ?? 'observe'
    const channel = (timeoutMs: number) =>
      new OfficeChannel(options.executable ?? '', {
        timeoutMs: options.timeoutMs ?? timeoutMs,
        idleMs: options.idleMs,
        restartDelayMs: options.restartDelayMs,
        spawn: options.spawn,
      })
    this.validation = channel(5000)
    this.policies = channel(1500)
  }
  counters() {
    return { ...this.totals }
  }
  private report(event: Diagnostic) {
    try {
      this.options.onDiagnostic?.(event)
    } catch {
      /* no observer can abort a save */
    }
  }
  private reason(error: unknown): Inspection {
    return {
      status: 'inconclusive',
      reason: error instanceof OfficeWorkerError ? error.reason : 'unavailable',
    }
  }

  async inspect(
    format: OfficeFormat,
    bytes: Uint8Array,
    signal?: AbortSignal,
  ): Promise<Inspection> {
    return this.inspectPayload(format, bytes, signal)
  }

  private async inspectPayload(
    format: OfficeFormat,
    bytes: Uint8Array | ChunkSource,
    signal?: AbortSignal,
  ): Promise<Inspection> {
    if (this.closed) return { status: 'inconclusive', reason: 'closed' }
    if (this.mode === 'off') return { status: 'inconclusive', reason: 'unavailable' }
    if (bytes.byteLength > MAX_BYTES) return { status: 'inconclusive', reason: 'size_limit' }
    if (format !== 'docx' && format !== 'pptx' && format !== 'xlsx')
      return { status: 'inconclusive', reason: 'unsupported_variant' }
    try {
      const raw = await this.validation.request(
        { op: 'inspect', format, length: bytes.byteLength },
        bytes,
        signal,
      )
      return inspection(raw)
    } catch (error) {
      return this.reason(error)
    }
  }

  /** Always validate before exposing the candidate to the destination. Observation
   * preserves the existing writer's decision. Guard mode requires a positive check. */
  async beforePublish(
    filename: string,
    source: Uint8Array | { staged: string },
    signal?: AbortSignal,
  ): Promise<(() => Promise<void>) | undefined> {
    const format = officeFormat(filename)
    if (!format || this.mode === 'off') return
    signal?.throwIfAborted()
    let report: Inspection
    let reserved = 0
    const checks: (() => Promise<void>)[] = []
    try {
      if ('staged' in source) {
        const check = await watchFileRevision(source.staged, true)
        checks.push(check)
        if (isAbsolute(filename)) checks.push(await watchFileRevision(filename))
        report = await inspectStage(
          source.staged,
          (size) => {
            if (this.stagedBytes + size > MAX_BYTES) throw new OfficeWorkerError('overloaded')
            reserved = size
            this.stagedBytes += size
          },
          check,
          (payload) =>
            payload instanceof Uint8Array
              ? this.inspect(format, payload, signal)
              : this.inspectPayload(format, payload, signal),
        )
      } else report = await this.inspect(format, source, signal)
    } catch (error) {
      if (error instanceof OfficeRevisionError) throw error
      report = this.reason(error)
    } finally {
      this.stagedBytes -= reserved
    }
    // A changed stage or destination is a real conflict even in observation
    // mode. A validation result for an earlier revision is never a write permit.
    const recheck = async () => {
      for (const check of checks) await check()
      signal?.throwIfAborted()
    }
    await recheck()
    const revision = checks.length ? recheck : undefined
    this.totals[report.status]++
    if (report.status === 'checked') return revision
    const code = report.status === 'invalid' ? report.issues[0]!.code : report.reason
    this.report({ kind: 'package', format, code })
    if (this.mode === 'guard') throw new OfficeInspectionError(report)
    return revision
  }

  async readLines(
    bytes: Uint8Array,
    first: number,
    last: number,
    limit: number,
    signal?: AbortSignal,
  ): Promise<WindowResult> {
    signal?.throwIfAborted()
    if (!this.closed && this.mode !== 'off') {
      try {
        const result = await nativeWindow(this.validation, bytes, first, last, limit, signal)
        signal?.throwIfAborted()
        if (result) {
          this.totals.nativeReads++
          return result
        }
      } catch {
        // This is a pure read over a pinned buffer. The local fallback has
        // no write authority. User cancellation must never restart a read.
        signal?.throwIfAborted()
      }
    }
    this.totals.fallbackReads++
    return localWindow(bytes, first, last, limit)
  }

  async decide(items: readonly Probe[], signal?: AbortSignal): Promise<Decision[]> {
    if (this.closed) throw new OfficeWorkerError('closed')
    if (this.mode === 'off') throw new OfficeWorkerError('unavailable')
    if (!items.length || items.length > MAX_BATCH) throw new OfficeWorkerError('overloaded')
    const clean = items.map(project)
    return decisions(
      await this.policies.request({ op: 'decide', items: clean }, undefined, signal),
      clean,
    )
  }

  /** Post-decision observation. Never delay the JS scheduler or change its result. */
  compare(probe: Probe, expected: Decision['value']) {
    if (this.closed || this.mode === 'off') return
    if (this.comparisons.length >= MAX_BATCH) {
      this.totals.unavailable++
      return
    }
    try {
      this.comparisons.push({ probe: project(probe), expected })
    } catch {
      this.totals.unavailable++
      return
    }
    if (this.comparisons.length === 1) queueMicrotask(() => this.submit())
  }

  private submit() {
    if (!this.comparisons.length || this.closed) return
    const batch = this.comparisons
    this.comparisons = []
    const task = this.decide(batch.map((item) => item.probe))
      .then(
        (results) => {
          for (const [i, r] of results.entries()) {
            if (r.value === batch[i]!.expected) this.totals.matched++
            else {
              this.totals.mismatch++
              this.report({ kind: 'policy', rule: r.kind, code: 'mismatch' })
            }
          }
        },
        () => {
          this.totals.unavailable += batch.length
          if (!this.closed)
            this.report({ kind: 'policy', rule: batch[0]!.probe.kind, code: 'unavailable' })
        },
      )
      .finally(() => this.pending.delete(task))
    this.pending.add(task)
  }

  async flush() {
    this.submit()
    await Promise.all([...this.pending])
  }

  close() {
    this.closed = true
    this.comparisons = []
    this.validation.close()
    this.policies.close()
  }
}

const scope = new AsyncLocalStorage<OfficeCore>()
let desktop: OfficeCore | undefined
export function currentOfficeCore(): OfficeCore | undefined {
  return scope.getStore() ?? desktop
}
/** The main process owns this lifecycle. The CLI instead uses an invocation scope. */
export function installDesktopCore(core: OfficeCore): () => void {
  desktop?.close()
  desktop = core
  return () => {
    if (desktop === core) desktop = undefined
    core.close()
  }
}
export function withOfficeCore<T>(core: OfficeCore, body: () => T): T {
  return scope.run(core, body)
}

export async function checkOfficeOutput(
  filename: string,
  source: Uint8Array | { staged: string },
  signal?: AbortSignal,
): Promise<(() => Promise<void>) | undefined> {
  return currentOfficeCore()?.beforePublish(filename, source, signal)
}

/** Line numbers are one-based. Only a bounded text result leaves the host. */
export async function readSourceLines(
  bytes: Uint8Array,
  first: number,
  last: number,
  limit = Number.MAX_SAFE_INTEGER,
  signal?: AbortSignal,
) {
  if (!Number.isSafeInteger(limit) || limit < 0) throw new RangeError('Invalid source budget.')
  const max = Math.min(limit, bytes.byteLength)
  signal?.throwIfAborted()
  const core = currentOfficeCore()
  const result = core
    ? await core.readLines(bytes, first, last, max, signal)
    : localWindow(bytes, first, last, max)
  if (result.status === 'outside') throw new LineRangeError(result.lines)
  return { lines: result.lines, text: result.text, truncated: result.truncated }
}

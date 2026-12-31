import { isObject, OfficeWorkerError, type Unavailable } from './channel'

/** These are host projections. Never send the original tool input, output or task. */
export type Effect = 'applied' | 'not_applied' | 'unknown'
export type Recovery = 'repeat_read' | 'verify_effect' | 'user_reconcile'
export type Action = 'wait_session' | 'wait_editor' | 'defer' | 'claim'
export type Capability = 'read' | 'preview' | 'edit' | 'external'
export interface EffectInput {
  recovery: Recovery
  denied: boolean
  isError: boolean
  changed: boolean
  complete: boolean
  mutated?: boolean | undefined
  effect?: Effect | undefined
  externalEffect?: Effect | undefined
}
export interface QueueState {
  sessionActive: boolean
  fileEntry: boolean
  waitingFile: boolean
  running: boolean
  sessionBusy: boolean
}
export type Probe =
  | { kind: 'effect'; input: EffectInput }
  | { kind: 'schedule'; input: QueueState }
  | { kind: 'recovery'; input: Capability }
export type Decision =
  | { kind: 'effect'; value: Effect }
  | { kind: 'schedule'; value: Action }
  | { kind: 'recovery'; value: Recovery }

const values = {
  effect: ['applied', 'not_applied', 'unknown'],
  recovery: ['repeat_read', 'verify_effect', 'user_reconcile'],
  schedule: ['wait_session', 'wait_editor', 'defer', 'claim'],
  capability: ['read', 'preview', 'edit', 'external'],
} as const

function oneOf<T extends string>(v: unknown, items: readonly T[]): v is T {
  return typeof v === 'string' && items.some((x) => x === v)
}
function invalid(): never {
  throw new OfficeWorkerError('protocol')
}
function flag(value: unknown): boolean {
  if (typeof value !== 'boolean') return invalid()
  return value
}
function optionalEffect(value: unknown): Effect | undefined {
  return value === undefined || oneOf(value, values.effect) ? value : invalid()
}

/** Construct a fresh, allowlisted message even when a structurally typed caller
 * supplies additional fields or a renderer lies about a string enum. */
export function project(input: Probe): Probe {
  switch (input.kind) {
    case 'schedule': {
      const q = input.input
      return {
        kind: 'schedule',
        input: {
          sessionActive: flag(q.sessionActive),
          fileEntry: flag(q.fileEntry),
          waitingFile: flag(q.waitingFile),
          running: flag(q.running),
          sessionBusy: flag(q.sessionBusy),
        },
      }
    }
    case 'effect': {
      const r = input.input
      if (!oneOf(r.recovery, values.recovery)) return invalid()
      return {
        kind: 'effect',
        input: {
          recovery: r.recovery,
          complete: flag(r.complete),
          changed: flag(r.changed),
          denied: flag(r.denied),
          isError: flag(r.isError),
          effect: optionalEffect(r.effect),
          externalEffect: optionalEffect(r.externalEffect),
          mutated: r.mutated === undefined ? undefined : flag(r.mutated),
        },
      }
    }
    case 'recovery':
      return oneOf(input.input, values.capability)
        ? { kind: 'recovery', input: input.input }
        : invalid()
    default:
      return invalid()
  }
}

export function decisions(raw: unknown, items: Probe[]): Decision[] {
  if (!Array.isArray(raw) || raw.length !== items.length) return invalid()
  return raw.map((item, i) => {
    if (!isObject(item) || item.kind !== items[i]?.kind) return invalid()
    if (item.kind === 'effect' && oneOf(item.value, values.effect))
      return { kind: 'effect', value: item.value }
    if (item.kind === 'schedule' && oneOf(item.value, values.schedule))
      return { kind: 'schedule', value: item.value }
    if (item.kind === 'recovery' && oneOf(item.value, values.recovery))
      return { kind: 'recovery', value: item.value }
    return invalid()
  })
}

export type OfficeFormat = 'docx' | 'pptx' | 'xlsx'
const issueCodes = [
  'invalid_zip',
  'duplicate_part',
  'invalid_part',
  'missing_content_types',
  'invalid_content_types',
  'missing_root_relationship',
  'invalid_relationships',
  'duplicate_relationship',
  'missing_target',
  'invalid_target',
  'missing_reference',
  'missing_main_part',
  'wrong_main_type',
  'wrong_root',
  'unbound_prefix',
  'invalid_xml',
] as const
const limitations = [
  'size_limit',
  'encoding',
  'dtd',
  'compression',
  'encrypted',
  'unsupported_variant',
] as const
export type Limitation = (typeof limitations)[number] | Unavailable
export type Finding = {
  code: (typeof issueCodes)[number]
  entry: number | null
  line: number | null
}
export type Inspection =
  | { status: 'checked'; parts: number }
  | { status: 'invalid'; parts: number; issues: Finding[] }
  | { status: 'inconclusive'; reason: Limitation }

function count(n: unknown, max: number) {
  if (typeof n !== 'number' || !Number.isSafeInteger(n) || n < 0 || n > max) return invalid()
  return n
}
export function inspection(v: unknown): Inspection {
  if (!isObject(v)) return invalid()
  if (v.status === 'inconclusive' && oneOf(v.reason, limitations))
    return { status: 'inconclusive', reason: v.reason }
  const parts = count(v.parts, 10000)
  if (v.status === 'checked' && parts >= 3 && !Object.hasOwn(v, 'issues'))
    return { status: 'checked', parts }
  if (
    v.status !== 'invalid' ||
    !Array.isArray(v.issues) ||
    !v.issues.length ||
    v.issues.length > 16
  )
    return invalid()
  const issues = v.issues.map((item) => {
    if (!isObject(item) || !oneOf(item.code, issueCodes)) return invalid()
    return {
      code: item.code,
      entry: item.entry === null ? null : count(item.entry, 9999),
      line: item.line === null ? null : count(item.line, 0xffffffff),
    }
  })
  return { status: 'invalid', parts, issues }
}

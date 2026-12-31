import { Buffer } from 'node:buffer'
import { MAX_BYTES, OfficeChannel, isObject, OfficeWorkerError } from './channel'

export type WindowResult =
  | { status: 'outside'; lines: number }
  | { status: 'range'; lines: number; text: string; truncated: boolean }
export class LineRangeError extends Error {
  constructor(lines: number) {
    super(`Line range must satisfy 1 <= startLine <= endLine <= ${lines}.`)
    this.name = 'LineRangeError'
  }
}
function windowText(bytes: Uint8Array, from: number, to: number) {
  // Offsets are already validated UTF-8 boundaries. Preserve a BOM at
  // byte zero and match the editor's LF projection without touching disk.
  return Buffer.from(bytes.buffer, bytes.byteOffset + from, to - from)
    .toString('utf8')
    .replace(/\r\n/g, '\n')
}
function afterCrLf(bytes: Uint8Array, at: number) {
  return at > 0 && bytes[at - 1] === 13 && bytes[at] === 10
}
function offset(x: unknown, max: number): x is number {
  return typeof x === 'number' && Number.isSafeInteger(x) && x >= 0 && x <= max
}
function utf8Boundary(bytes: Uint8Array, n: number) {
  return n === bytes.byteLength || (bytes[n]! & 0xc0) !== 0x80
}
export async function nativeWindow(
  channel: OfficeChannel,
  bytes: Uint8Array,
  first: number,
  last: number,
  limit: number,
  signal?: AbortSignal,
): Promise<WindowResult | undefined> {
  if (![first, last, limit].every((n) => offset(n, MAX_BYTES + 1)) || bytes.byteLength > MAX_BYTES)
    return
  const result = await channel.request(
    { op: 'lines', length: bytes.byteLength, first, last, limit },
    bytes,
    signal,
  )
  if (!isObject(result) || result.status === 'unsupported') return
  const { lines, from, to, truncated } = result
  if (!offset(lines, bytes.byteLength + 1) || lines < 1) throw new OfficeWorkerError('protocol')
  if (result.status === 'outside' && (first < 1 || last < first || last > lines))
    return { status: 'outside', lines }
  if (
    result.status !== 'range' ||
    first < 1 ||
    last < first ||
    last > lines ||
    !offset(from, bytes.byteLength) ||
    !offset(to, bytes.byteLength) ||
    from > to ||
    (first === 1 ? from !== 0 : from === 0 || bytes[from - 1] !== 10) ||
    typeof truncated !== 'boolean' ||
    !utf8Boundary(bytes, to) ||
    afterCrLf(bytes, to) ||
    (!truncated &&
      to !== bytes.byteLength &&
      bytes[to] !== 10 &&
      !(bytes[to] === 13 && bytes[to + 1] === 10)) ||
    to - from > limit * 4
  )
    throw new OfficeWorkerError('protocol')
  const text = windowText(bytes, from, to)
  if (text.length > limit) throw new OfficeWorkerError('protocol')
  return { status: 'range', text, lines, truncated }
}

/** Fallback for disabled or older workers. It never allocates one string per line. */
export function localWindow(
  bytes: Uint8Array,
  first: number,
  last: number,
  limit: number,
): WindowResult {
  const source = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let lines = 1,
    from = 0,
    to = source.length
  for (let at = source.indexOf(10); at !== -1; at = source.indexOf(10, at + 1)) {
    if (lines === last) to = afterCrLf(source, at) ? at - 1 : at
    if (++lines === first) from = at + 1
  }
  if (
    !Number.isInteger(first) ||
    !Number.isInteger(last) ||
    first < 1 ||
    last < first ||
    last > lines
  )
    return { status: 'outside', lines }
  const preview = windowText(source, from, Math.min(to, from + 4 * limit + 4))
  let end = Math.min(limit, preview.length)
  if (end < preview.length && end > 0 && /[\ud800-\udbff]/.test(preview[end - 1]!)) end--
  return { status: 'range', lines, text: preview.slice(0, end), truncated: preview.length > end }
}

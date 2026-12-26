import { documentCommandError } from '../../../shell/src/shared/document-tool-contracts'

export type MarkdownWorkspaceCommand = Record<string, unknown>

export interface MarkdownMutation {
  ok: boolean
  changed: number
  description: string
  text: string
}

function integer(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) ? value : undefined
}

export function inspectLiveMarkdown(text: string) {
  const lines = text.split(/\r?\n/)
  const blocks = lines.flatMap((line, index) => {
    const heading = /^(#{1,6})\s+(.+?)\s*$/.exec(line)
    return heading
      ? [{ id: `line-${index + 1}`, type: `heading-${heading[1]!.length}`, text: heading[2]! }]
      : []
  })
  return {
    title: blocks[0]?.text ?? '',
    textLength: text.length,
    pageEstimate: Math.max(1, Math.ceil(Math.max(1, lines.length) / 40)),
    blocks,
  }
}

export function readLiveMarkdown(
  text: string,
  request: Record<string, unknown> = {},
): { text: string; truncated: boolean } {
  const maxChars = Math.min(Math.max(integer(request.maxChars) ?? 80_000, 1), 500_000)
  const startLine = integer(request.startLine)
  const endLine = integer(request.endLine)
  if (startLine !== undefined || endLine !== undefined) {
    const lines = text.split(/\r?\n/)
    const start = startLine ?? 1
    const end = endLine ?? start
    if (start < 1 || end < start || end > lines.length)
      throw new Error(`Line range must satisfy 1 <= startLine <= endLine <= ${lines.length}.`)
    const selected = lines.slice(start - 1, end).join('\n')
    return { text: selected.slice(0, maxChars), truncated: selected.length > maxChars }
  }
  return { text: text.slice(0, maxChars), truncated: text.length > maxChars }
}

export function searchLiveMarkdown(text: string, query: unknown) {
  const needle = String(query ?? '')
    .trim()
    .toLocaleLowerCase()
  if (!needle) return []
  return text
    .split(/\r?\n/)
    .map((line, index) => ({ line, index }))
    .filter(({ line }) => line.toLocaleLowerCase().includes(needle))
    .slice(0, 100)
    .map(({ line, index }) => ({
      line: index + 1,
      preview: line.trim().slice(0, 500),
      location: { line: index + 1 },
    }))
}

/** Same line-oriented semantic contract used by the closed-file session. */
function lineEnd(text: string, line: number) {
  let n = 0
  for (const match of text.matchAll(/\r?\n/g)) if (++n === line) return match.index
  return text.length
}

/** Read-by-line exposes LF, including for a CRLF source. Match that view but
 * splice the original bytes' text, leaving all unrelated line endings intact. */
function replaceLiteral(
  current: string,
  find: string,
  replacement: string,
  firstOnly: boolean,
  eol: string,
) {
  const view = current.replace(/\r\n/g, '\n')
  const needle = find.replace(/\r\n/g, '\n')
  if (needle === replacement.replace(/\r\n/g, '\n'))
    return { text: current, changed: 0, matched: !!needle && view.includes(needle) }
  if (!needle) return { text: current, changed: 0, matched: false }
  let at = 0,
    original = 0,
    last = 0,
    changed = 0
  const fragments: string[] = []
  const advance = (end: number) => {
    if (view.length === current.length) {
      at = original = end
      return
    }
    while (at < end) {
      if (current[original] === '\r' && current[original + 1] === '\n') original++
      at++
      original++
    }
  }
  while (at < view.length) {
    const hit = view.indexOf(needle, at)
    if (hit < 0) break
    advance(hit)
    const start = original
    advance(hit + needle.length)
    const local = current.slice(start, original).match(/\r?\n/)?.[0] ?? eol
    fragments.push(current.slice(last, start), replacement.replace(/\r?\n/g, local))
    changed++
    last = original
    if (firstOnly) break
  }
  if (!changed) return { text: current, changed: 0, matched: false }
  fragments.push(current.slice(last))
  return { text: fragments.join(''), changed, matched: true }
}

/** The full working text is private to the editor. Errors must not send the
 * entire draft back to the model, event log or diagnostics. */
export function markdownReceipt({ text: _text, ...receipt }: MarkdownMutation) {
  if (receipt.ok) return receipt
  return {
    ...receipt,
    effect: 'not_applied' as const,
    next: 'Read the affected lines with md.read or locate the text with md.search. Check whether the requested change is already present. Do not repeat unchanged arguments.',
  }
}

export function mutateLiveMarkdown(
  current: string,
  command: MarkdownWorkspaceCommand,
): MarkdownMutation {
  const invalid = documentCommandError('md', command)
  if (invalid) return { ok: false, changed: 0, description: invalid, text: current }
  // Preserve a UTF-8 signature at byte zero across insertions and line edits.
  if (current.startsWith('\uFEFF')) {
    const plain = current.replace(/^\uFEFF+/, '')
    const result = mutateLiveMarkdown(plain, {
      ...command,
      ...(typeof command.find === 'string' ? { find: command.find.replace(/^\uFEFF/, '') } : {}),
      ...(typeof command.query === 'string' ? { query: command.query.replace(/^\uFEFF/, '') } : {}),
    })
    return {
      ...result,
      text: current.slice(0, current.length - plain.length) + result.text.replace(/^\uFEFF/, ''),
    }
  }
  const eol = current.match(/\r?\n/)?.[0] ?? '\n'
  const kind =
    typeof command.kind === 'string'
      ? command.kind
      : typeof command.operation === 'string'
        ? command.operation
        : 'replace_text'
  const content =
    typeof command.content === 'string'
      ? command.content
      : typeof command.text === 'string'
        ? command.text
        : ''
  let next = current
  let changed = 0
  if (kind === 'insert' || kind === 'insert_content') {
    const afterLine = integer(command.afterLine) ?? 0
    const lines = current.split(/\r?\n/)
    if (afterLine < 0 || afterLine > lines.length) {
      return {
        ok: false,
        changed: 0,
        description: 'afterLine is outside the document.',
        text: current,
      }
    }
    if (!content) {
      return { ok: false, changed: 0, description: 'Provide Markdown content.', text: current }
    }
    const at = afterLine === 0 ? 0 : lineEnd(current, afterLine)
    const joiner = current.slice(at).match(/^\r?\n/)?.[0] ?? eol
    const added = content.replace(/\r?\n/g, joiner)
    next =
      afterLine === 0
        ? added + joiner + current
        : current.slice(0, at) + joiner + added + current.slice(at)
    changed = 1
  } else {
    const find =
      typeof command.find === 'string'
        ? command.find
        : typeof command.query === 'string'
          ? command.query
          : ''
    const replacement = typeof command.replace === 'string' ? command.replace : content
    const startLine = integer(command.startLine)
    const endLine = integer(command.endLine)
    if (startLine !== undefined || endLine !== undefined) {
      const lines = current.split(/\r?\n/)
      const start = startLine ?? 1
      const end = endLine ?? start
      if (start > lines.length || end > lines.length) {
        return {
          ok: false,
          changed: 0,
          description: 'Line range is outside the document.',
          text: current,
        }
      }
      const previous = start === 1 ? 0 : lineEnd(current, start - 1)
      const from = start === 1 ? 0 : previous + (current[previous] === '\r' ? 2 : 1)
      const to = lineEnd(current, end)
      const existing = current.slice(from, to)
      const joiner = existing.match(/\r?\n/)?.[0] ?? current.slice(to).match(/^\r?\n/)?.[0] ?? eol
      next =
        existing.replace(/\r\n/g, '\n') === replacement.replace(/\r\n/g, '\n')
          ? current
          : current.slice(0, from) + replacement.replace(/\r?\n/g, joiner) + current.slice(to)
      changed = 1
    } else if (!find) {
      return {
        ok: false,
        changed: 0,
        description: 'Provide find text or a line range.',
        text: current,
      }
    } else {
      const result = replaceLiteral(current, find, replacement, command.firstOnly === true, eol)
      next = result.text
      if (!result.matched)
        return {
          ok: false,
          changed: 0,
          description: 'No matching Markdown content.',
          text: current,
        }
      changed = result.changed
    }
  }
  if (next === current)
    return {
      ok: true,
      changed: 0,
      description: 'Markdown content is already unchanged.',
      text: current,
    }
  return {
    ok: true,
    changed,
    description:
      kind === 'insert' || kind === 'insert_content'
        ? 'Inserted Markdown content.'
        : `Updated Markdown (${changed} replacement${changed === 1 ? '' : 's'}).`,
    text: next,
  }
}

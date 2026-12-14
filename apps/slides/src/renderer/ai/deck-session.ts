import type { AgentMessage } from '@genoffice/agent-core'
import { parseOutlineJson } from './outline-json'
import type { ContentOutlinePage } from './deck-creation'
import { validateContentOutline } from './deck-creation'

export interface OutlineBadge {
  id: string
  count: number
  done: number
  status: 'ready' | 'partial' | 'review' | 'complete' | 'blocked' | 'running'
}
type SavedReview = {
  id: string
  topic: string
  pages: ContentOutlinePage[]
  templateIds: string[]
  dataSource?: unknown
}
export function plainText(value: unknown): string {
  if (typeof value === 'string') return value.trim()
  if (Array.isArray(value) && value.every((v) => typeof v === 'string'))
    return value
      .map((v) => v.trim())
      .filter(Boolean)
      .join('\n')
  return ''
}
/** Tolerate presentation-only differences. No eval, URL inference, rewriting
 * approved text, or truncation of user content. */
export function looseOutline(value: unknown): ContentOutlinePage[] | null {
  if (typeof value === 'string' && value.length < 1_500_000) {
    value = parseOutlineJson(value)
  }
  if (value && typeof value === 'object' && !Array.isArray(value))
    value = (value as Record<string, unknown>).pages
  if (!Array.isArray(value) || value.length > 200) return null
  return validateContentOutline(
    value.map((raw) => {
      if (!raw || typeof raw !== 'object') return raw
      const p = raw as Record<string, unknown>
      return {
        title: plainText(p.title ?? p.heading),
        brief: plainText(p.brief ?? p.content ?? p.summary ?? p.bullets ?? p.points),
      }
    }),
  )
}

export function editPages(pages: ContentOutlinePage[], input: Record<string, unknown>) {
  if (input.pages != null && input.changes != null) return null
  const result = input.pages == null ? structuredClone(pages) : looseOutline(input.pages)
  if (!result) return null
  if (input.changes != null) {
    if (!Array.isArray(input.changes) || input.changes.length > 200) return null
    for (const patch of input.changes) {
      if (!patch || typeof patch !== 'object' || Array.isArray(patch)) return null
      const index = Number(patch.page) - 1
      if (
        !Number.isInteger(index) ||
        !result[index] ||
        (patch.title == null && patch.brief == null)
      )
        return null
      if (patch.title != null) result[index]!.title = plainText(patch.title)
      if (patch.brief != null) result[index]!.brief = plainText(patch.brief)
    }
  }
  return validateContentOutline(result)
}
/** Imported history is source material for a new review only. A message
 * cannot supply a write authorization, a file or a local resource path. */
export function previousReview(
  history: readonly AgentMessage[],
  id?: string,
): SavedReview | undefined {
  for (let i = history.length - 1; i >= 1; i--) {
    const row = history[i],
      before = history[i - 1]
    if (row?.role !== 'tool' || before?.role !== 'assistant') continue
    for (const result of [...row.results].reverse()) {
      if (
        result.isError ||
        !['prepare_deck_outline', 'edit_deck_outline'].includes(result.name) ||
        !before.toolCalls?.some((c) => c.id === result.id && c.name === result.name)
      )
        continue
      try {
        const data = JSON.parse(result.output)
        if (
          data?.status !== 'approved' ||
          typeof data.outline_id !== 'string' ||
          (id && id !== data.outline_id)
        )
          continue
        const pages = validateContentOutline(data.pages)
        if (!pages || !plainText(data.topic)) continue
        const templateIds = Array.isArray(data.template_references)
          ? data.template_references
              .map((v: { id?: unknown }) => v?.id)
              .filter((v: unknown) => typeof v === 'string')
          : []
        if (
          typeof data.user_template_id === 'string' &&
          !templateIds.includes(data.user_template_id)
        )
          templateIds.unshift(data.user_template_id)
        return { id: data.outline_id, topic: plainText(data.topic), pages, templateIds }
      } catch {
        /* Ignore incomplete or compacted receipts. */
      }
    }
  }
  return
}

export function continueRequest(request: string, previous?: string): boolean {
  const text = request.trim()
  if (!text) return false
  if (previous && previous.trim() === text) return true
  return (
    /^(?:请|麻烦|帮我|接着|请帮我|现在|直接|好的?[，, ]*)*(?:继续|恢复生成|接着生成|重试|从断点|沿用(?:刚才|之前|原|已确认)|resume\b|continue\b|retry\b)/i.test(
      text,
    ) &&
    !/(?:重新开始|从头|换(?:一个|个)主题|另做|全新|new (?:deck|presentation)|start over)/i.test(
      text,
    )
  )
}
/** A compact fingerprint of the editor contents, not just page count. */
export async function canvasDigest(slides: unknown): Promise<string> {
  const bytes = new TextEncoder().encode(JSON.stringify(slides))
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)), (v) =>
    v.toString(16).padStart(2, '0'),
  ).join('')
}
export function compactContext(parts: (string | undefined)[], max: number) {
  const seen = new Set<string>()
  const result: string[] = []
  for (const part of parts)
    for (const line of part?.split(/\r?\n/) ?? []) {
      const key = line.trim()
      if (!key || seen.has(key)) continue
      seen.add(key)
      result.push(key)
    }
  const text = result.join('\n')
  return text.length <= max ? text : text.slice(0, max - 1) + '…'
}
export function compactSlideResult(name: string, value: string, full = false) {
  if (full || value.length <= 1800 || value.endsWith('full=true for full results.')) return value
  if (name === 'get_slide_resource') {
    try {
      const detail = JSON.parse(value)
      if (!detail || typeof detail !== 'object' || detail.guideExcerpt || detail.resourceExcerpt)
        return value
      if (typeof detail.designGuide === 'string' && detail.designGuide.length > 1350) {
        detail.designGuide = compactContext([detail.designGuide], 1250)
        detail.guideExcerpt = true
      }
      // Template internals (sample text, node IDs and style declarations)
      // stay in the local resource resolver unless requested explicitly.
      if (Array.isArray(detail.pages))
        detail.pages = detail.pages.map((p: Record<string, unknown>) => ({
          id: p.id,
          role: p.role,
          name: p.name,
          fit: p.fit,
        }))
      if (Array.isArray(detail.slots))
        detail.slots = detail.slots.map((s: Record<string, unknown>) => ({
          id: s.id,
          kind: s.kind,
          required: s.required,
          box: s.box,
          sizePt: (s.style as { sizePt?: number } | null)?.sizePt,
        }))
      detail.resourceExcerpt = true
      detail.next =
        'Pass the ID to generate_deck. Use full=true for original slots, page metadata and style guide.'
      const short = JSON.stringify(detail)
      return short.length < value.length ? short : value
    } catch {
      return value
    }
  }
  if (name === 'web_search' || name === 'web_fetch') {
    // Each source starts with title then URL. Keep complete URLs and
    // attribution, even when the excerpt contains multiple paragraphs.
    const limit = name === 'web_search' ? 360 : 2100
    const parts = value.split(/\n\n(?=[^\n]+\nhttps?:\/\/\S+\n)/)
    if (parts.length <= 1) return value
    const header = parts.shift()!
    const short = parts.map((part) => {
      const [title, url, ...body] = part.split('\n')
      return [title, url, compactContext([body.join('\n')], limit)].join('\n')
    })
    const formatted = [compactContext([header], 700), ...short].join('\n\n')
    return formatted.length < value.length
      ? formatted +
          '\n\nExcerpts only. Use web_fetch for source text or full=true for full results.'
      : value
  }
  return value
}

/** Projection for old conversations only. The durable history and full
 * tool receipts stay intact. Full reads requested by the model are honored. */
export function compactSlideHistory(messages: AgentMessage[]): AgentMessage[] {
  const full = new Set<string>()
  return messages.map((row) => {
    if (row.role === 'assistant') {
      for (const call of row.toolCalls ?? [])
        if (call.input?.full === true || call.input?.includeSource === true) full.add(call.id)
    }
    if (row.role !== 'tool') return row
    return {
      ...row,
      results: row.results.map((r) => {
        if (r.isError || full.has(r.id)) return r
        const output = compactSlideResult(r.name, r.output)
        return output === r.output ? r : { ...r, output }
      }),
    }
  })
}

/** A sparse visual instruction can target a page number. An unnumbered
 * title is safe only when unique. Cover and closing titles often match. */
export function alignVisualHints(
  pages: readonly ContentOutlinePage[],
  hints: readonly Record<string, unknown>[],
): Array<Record<string, unknown> | undefined> | null {
  if (!hints.length) return []
  if (hints.length > 200) return null
  const aligned = new Array<Record<string, unknown> | undefined>(pages.length)
  const positional = hints.length === pages.length && !hints.some((hint) => hint?.page != null)
  for (const [index, hint] of hints.entries()) {
    if (!hint || typeof hint !== 'object' || Array.isArray(hint)) return null
    let target: number
    if (positional) target = index
    else if (hint.page != null) target = Number(hint.page) - 1
    else {
      const explicit =
        ['media', 'slots', 'spec', 'motion', 'resource_id', 'attachment'].some((k) =>
          Object.hasOwn(hint, k),
        ) ||
        (Array.isArray(hint.image_queries) &&
          hint.image_queries.some((item) =>
            /^(?:https?|attachment|ppt-master):\/\//i.test(String(item)),
          ))
      const matches = pages.flatMap((page, i) =>
        page.title === hint.title && (hint.brief == null || page.brief === hint.brief) ? [i] : [],
      )
      if (matches.length !== 1) {
        if (explicit) return null
        continue
      }
      target = matches[0]!
    }
    if (!Number.isInteger(target) || !pages[target] || aligned[target]) return null
    aligned[target] = hint
  }
  return aligned
}

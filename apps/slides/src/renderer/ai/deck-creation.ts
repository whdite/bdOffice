import type {
  TemplateChoiceSummary,
  VisualTemplateReference,
} from '@genoffice/pipelines/slides/draft-layout'

/** This is the content review contract. Keep design and resource parameters
 * out of it: approval covers the editable text and page order only. */
export interface ContentOutlinePage {
  title: string
  brief: string
}

export const OUTLINE_PAGE_LIMIT = 200
export const OUTLINE_TITLE_LIMIT = 300
export const OUTLINE_BRIEF_LIMIT = 6000

export interface DeckOutlineDraft {
  topic: string
  baseTemplate: TemplateChoiceSummary | null
  visualStyle?: TemplateChoiceSummary | null
  designTemplate?: TemplateChoiceSummary | null
  templateReferences?: VisualTemplateReference[]
  pages: ContentOutlinePage[]
  replacesExisting?: boolean
  /** A pending generation can preserve these already-rendered pages. */
  retainedPages?: number
}

export type DeckOutlineReview =
  { approved: true; pages: ContentOutlinePage[] } | { approved: false }

export type VisualTemplatePick =
  { confirmed: true; references: VisualTemplateReference[] } | { confirmed: false }

export function validateContentOutline(value: unknown): ContentOutlinePage[] | null {
  if (!Array.isArray(value) || value.length < 1 || value.length > OUTLINE_PAGE_LIMIT) return null
  const result: ContentOutlinePage[] = []
  for (const raw of value) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null
    const { title, brief } = raw as Record<string, unknown>
    if (typeof title !== 'string' || typeof brief !== 'string') return null
    const t = title.trim()
    const b = brief.trim()
    if (!t || !b || t.length > OUTLINE_TITLE_LIMIT || b.length > OUTLINE_BRIEF_LIMIT) return null
    // Intentionally discard layout, image, style, resource and geometry fields.
    result.push({ title: t, brief: b })
  }
  return result
}

/** A fallback visual role, never a rewrite of reviewed text. */
export function outlineVisualRole(page: ContentOutlinePage, index: number, total: number) {
  const text = page.title + '\n' + page.brief
  if (index === 0 && total > 1) return { type: 'cover', layout: 'cover' }
  if (
    /总结|结论|展望|谢谢|感谢|closing|conclusion|summary|thank you/i.test(page.title) &&
    index === total - 1
  )
    return { type: 'closing', layout: 'closing' }
  if (/目录|议程|agenda|contents/i.test(page.title)) return { type: 'content', layout: 'agenda' }
  if (/对比|比较|优劣|comparison|versus/i.test(text)) return { type: 'content', layout: 'compare' }
  if (/路线图|时间轴|里程碑|流程|阶段|timeline|roadmap|milestone|process/i.test(text))
    return { type: 'content', layout: 'timeline' }
  if (/图表|趋势|柱状|折线|chart|trend/i.test(text)) return { type: 'data', layout: 'chart' }
  if (/表格|清单|table|matrix/i.test(text)) return { type: 'data', layout: 'table' }
  if (/指标|营收|利润|KPI|metric|revenue/i.test(text)) return { type: 'data', layout: 'kpi' }
  return { type: 'content', layout: 'explain' }
}

/** Merge only visual decisions onto user-approved text, in its exact order.
 * The planner may propose resources, but a changed title/brief is ignored. */
export function designApprovedPage(
  page: ContentOutlinePage,
  index: number,
  count: number,
  hint: unknown,
  allowResolved = false,
): Record<string, unknown> {
  const row =
    hint && typeof hint === 'object' && !Array.isArray(hint)
      ? (hint as Record<string, unknown>)
      : {}
  const role = outlineVisualRole(page, index, count)
  const type =
    typeof row.type === 'string' && ['cover', 'content', 'data', 'closing'].includes(row.type)
      ? row.type
      : role.type
  return {
    title: page.title,
    brief: page.brief,
    type,
    layout:
      typeof row.layout === 'string' && row.layout.trim()
        ? row.layout.trim().slice(0, 200)
        : role.layout,
    ...(typeof row.resource_id === 'string' ? { resource_id: row.resource_id } : {}),
    ...(Array.isArray(row.image_queries)
      ? {
          image_queries: row.image_queries
            .filter((v): v is string => typeof v === 'string')
            .slice(0, 6),
        }
      : {}),
    // Explicit post-review resource resolutions are useful (charts/tables,
    // icons). Do not carry them forward from a different text outline.
    ...(allowResolved && row.title === page.title && row.brief === page.brief
      ? {
          ...(row.slots && typeof row.slots === 'object' ? { slots: row.slots } : {}),
          ...(row.spec && typeof row.spec === 'object' ? { spec: row.spec } : {}),
        }
      : {}),
  }
}

import type { SectionSettings } from './types'

export const PAPER_TWIPS = {
  A4: { w: 11906, h: 16838 },
  Letter: { w: 12240, h: 15840 },
} as const

export const DEFAULT_BODY_TWIPS = PAPER_TWIPS.A4.w - 2 * 1440

/** SectionSettings already includes the binding gutter in the relevant margin.
 * With unequal columns and no placement information, fit the narrowest one. */
export function tableContainerTwips(
  section?: Pick<
    SectionSettings,
    'pageWidth' | 'marginLeft' | 'marginRight' | 'columns' | 'colWidths' | 'colSpace'
  >,
  column?: number,
): number {
  if (!section) return DEFAULT_BODY_TWIPS
  const body = section.pageWidth - section.marginLeft - section.marginRight
  if (!Number.isFinite(body) || body <= 0) return DEFAULT_BODY_TWIPS
  const count = Math.max(1, Math.trunc(section.columns) || 1)
  if (count === 1) return Math.floor(body)
  const widths = section.colWidths
  if (widths?.length === count && widths.every((v) => Number.isFinite(v) && v > 0)) {
    const narrowest = widths.reduce((a, b) => Math.min(a, b), body)
    return Math.floor(Math.min(body, column == null ? narrowest : (widths[column] ?? narrowest)))
  }
  return Math.max(
    1,
    Math.floor((body - (count - 1) * Math.max(0, section.colSpace ?? 720)) / count),
  )
}

/** Distribute whole twips in proportion to weights. The last boundary is
 * always the declared total, including for thirds and other repeating ratios. */
export function distributeTableWidths(total: number, weights: readonly number[]): number[] {
  if (!weights.length) return []
  const limit = Math.max(
    weights.length,
    Number.isFinite(total) ? Math.floor(total) : DEFAULT_BODY_TWIPS,
  )
  const safe = weights.map((w) => (Number.isFinite(w) && w > 0 ? w : 0))
  let sum = safe.reduce((a, b) => a + b, 0)
  if (!sum || !Number.isFinite(sum)) {
    safe.fill(1)
    sum = safe.length
  }
  let consumed = 0,
    previous = 0
  return safe.map((w, i) => {
    consumed += w
    const boundary =
      i === safe.length - 1
        ? limit
        : Math.min(
            limit - (safe.length - i - 1),
            Math.max(previous + 1, Math.round((consumed / sum) * limit)),
          )
    const size = boundary - previous
    previous = boundary
    return size
  })
}

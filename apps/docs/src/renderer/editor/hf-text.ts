/**
 * Plain-text view of a header/footer part, shared by the on-canvas editing
 * surface and the AI set_header_footer tool: paragraphs edit as lines, the
 * invisible PAGE / NUMPAGES / SECTIONPAGES field sentinels as visible {PAGE} /
 * {NUMPAGES} / {SECTIONPAGES} tokens. Layout-table rows (cells) and images stay out of the text flow and
 * keep their original content.
 */
import {
  BUILT_IN_HF_TAB_STOPS,
  PAGE_MARK,
  SECTION_PAGES_MARK,
  TOTAL_PAGES_MARK,
  type HeaderFooter,
  type HfImage,
  type HfParagraph,
  type ParaAlign,
  type Run,
  type StyleInfo,
} from '@genoffice/docx-engine'

export const PAGE_TOKEN = '{PAGE}'
export const TOTAL_TOKEN = '{NUMPAGES}'
export const SECTION_TOKEN = '{SECTIONPAGES}'

export type HfKind = 'header' | 'footer'
export type HfVariant = 'default' | 'first' | 'even'
export type HfSlot = `${HfKind}${'' | 'First' | 'Even'}`
export type HfAlignment = 'left' | 'center' | 'right'
export type HfAlignments = Partial<Record<HfSlot, ParaAlign | 'mixed' | null>>

export function hfSlot(kind: HfKind, view: HfVariant): HfSlot {
  return view === 'default' ? kind : view === 'first' ? `${kind}First` : `${kind}Even`
}

/** effective paragraphs: rich paras when present, else the legacy single line */
export function hfParasOf(value: HeaderFooter, images?: HfImage[] | null): HfParagraph[] {
  if (value.paras?.length) return value.paras
  const runs: Run[] = value.text ? [{ text: value.text }] : []
  if (value.pageNumber && !value.text.includes('#') && !value.text.includes(PAGE_MARK)) {
    runs.push({ text: runs.length > 0 ? ` ${PAGE_MARK}` : PAGE_MARK })
  }
  // Word reserves exactly the picture height for a picture-only part: no text line
  if (runs.length === 0 && images?.some((im) => !im.floating)) return []
  return [{ align: 'center', runs }]
}

/**
 * The line a new header or footer starts with in Word: one paragraph in the
 * document's Header / Footer style, left-aligned with a center and a right tab
 * stop, or in Word's built-in definition when the document has none (the save
 * adds it). Its properties are resolved here like a parsed strip paragraph's.
 */
export function hfBlankPara(
  kind: 'header' | 'footer',
  styles?: ReadonlyMap<string, StyleInfo>,
): HfParagraph {
  const id = kind === 'header' ? 'Header' : 'Footer'
  const own =
    styles?.get(id) ??
    [...(styles?.values() ?? [])].find((s) => s.type === 'paragraph' && s.name === kind)
  if (!own)
    return {
      styleId: id,
      tabStops: [...BUILT_IN_HF_TAB_STOPS],
      spaceAfter: 0,
      lineSpacing: 1,
      lineRule: 'auto',
      lineRawTwips: 240,
      runs: [],
    }
  const d = own.display ?? {}
  return {
    styleId: own.styleId,
    ...(d.align ? { align: d.align } : {}),
    ...(d.tabStops ? { tabStops: d.tabStops } : {}),
    ...(d.spaceAfterTwips !== undefined ? { spaceAfter: d.spaceAfterTwips } : {}),
    ...(d.lineSpacing !== undefined ? { lineSpacing: d.lineSpacing } : {}),
    ...(d.lineRule ? { lineRule: d.lineRule } : {}),
    ...(d.lineRawTwips !== undefined ? { lineRawTwips: d.lineRawTwips } : {}),
    runs: [],
  }
}

/** a part with nothing in it yet: no paragraph, text or page number */
export function hfIsBlank(value: HeaderFooter): boolean {
  return !value.paras?.length && !value.text && !value.pageNumber
}

/** Pictures are not editable: they leave the text runs and return to the
 *  same side of the text they came from (a logo before the title stays first). */
export function hfPictureRuns(runs: Run[]): { leading: Run[]; text: Run[]; trailing: Run[] } {
  const leading: Run[] = []
  const text: Run[] = []
  const trailing: Run[] = []
  for (const run of runs) {
    if (run.image) {
      ;(text.length > 0 ? trailing : leading).push({ ...run, text: '' })
      if (run.text === '') continue
    }
    const { image: _image, ...rest } = run
    text.push(rest)
  }
  return { leading, text, trailing }
}

/** editable text of the part: one line per text paragraph, field sentinels as tokens */
export function hfEditText(value: HeaderFooter): string {
  return hfParasOf(value)
    .filter((p) => !p.cells)
    .map((p) =>
      p.runs
        .filter((r) => !r.del)
        .map((r) => r.text)
        .join(''),
    )
    .join('\n')
    .replaceAll(PAGE_MARK, PAGE_TOKEN)
    .replaceAll(TOTAL_PAGES_MARK, TOTAL_TOKEN)
    .replaceAll(SECTION_PAGES_MARK, SECTION_TOKEN)
}

function isFlowText(para: HfParagraph): boolean {
  return !para.cells && !para.boxAnchored && para.runs.some((run) => !run.del && run.text !== '')
}

/** Read the same editable paragraphs that an alignment write will change. */
export function hfTextAlignment(value: HeaderFooter | null): ParaAlign | 'mixed' | null {
  const alignments = new Set(
    value
      ? hfParasOf(value)
          .filter(isFlowText)
          .map((para) => para.align ?? 'left')
      : [],
  )
  return alignments.size > 1 ? 'mixed' : (alignments.values().next().value ?? null)
}

export function hfAlignments(
  valueOf: (kind: HfKind, view: HfVariant) => HeaderFooter | null,
): HfAlignments {
  const result: HfAlignments = {}
  for (const kind of ['header', 'footer'] as const) {
    for (const view of ['default', 'first', 'even'] as const)
      result[hfSlot(kind, view)] = hfTextAlignment(valueOf(kind, view))
  }
  return result
}

/** Align existing rich paragraphs without reconstructing their text or fields. */
export function applyHfAlignment(value: HeaderFooter, align: HfAlignment): HeaderFooter | null {
  const paras = hfParasOf(value)
  if (!paras.some(isFlowText)) return null
  const { keepContent: _keepContent, pictureOnly: _pictureOnly, ...part } = value
  return {
    ...part,
    paras: paras.map((para) => (isFlowText(para) ? { ...para, align } : para)),
  }
}

export function applyHfUpdate(
  value: HeaderFooter | null,
  text: string | undefined,
  align?: HfAlignment,
): HeaderFooter | null {
  const updated = text === undefined ? value : applyHfText(value, text)
  return updated && align ? applyHfAlignment(updated, align) : updated
}

/** Validate both the live editor and explicit-section CLI operations before mutation. */
export function parseHfUpdate(
  input: Record<string, unknown>,
):
  | { ok: true; text: string | undefined; align: HfAlignment | undefined }
  | { ok: false; error: string } {
  const { text: raw, align } = input
  if (raw !== undefined && typeof raw !== 'string')
    return { ok: false, error: 'text must be a string' }
  if (align !== undefined && align !== 'left' && align !== 'center' && align !== 'right')
    return { ok: false, error: 'align must be "left", "center" or "right"' }
  if (raw === undefined && align === undefined)
    return { ok: false, error: 'provide text, align, or both' }
  const text = raw?.includes('\n') ? raw : raw?.replace(/\\n/g, '\n')
  if (text !== undefined && text.length > 2000)
    return { ok: false, error: 'text is too long for a header/footer (2000 characters max)' }
  return { ok: true, text, align }
}

/**
 * Map edited lines back onto the part: each line keeps its original
 * paragraph's format and first-run styling (extra lines reuse the last
 * template), cells rows are spliced back at their original positions.
 */
export function applyHfText(value: HeaderFooter | null, text: string): HeaderFooter {
  const base = value ?? { text: '' }
  const paras = hfParasOf(base)
  const lines = text
    .replace(/\n+$/, '')
    .replaceAll(PAGE_TOKEN, PAGE_MARK)
    .replaceAll(TOTAL_TOKEN, TOTAL_PAGES_MARK)
    .replaceAll(SECTION_TOKEN, SECTION_PAGES_MARK)
    .split('\n')
  const textParas = paras.filter((p) => !p.cells)
  const templates: HfParagraph[] =
    textParas.length > 0 ? textParas : [{ align: 'center', runs: [] }]
  const edited: HfParagraph[] = lines.map((line, i) => {
    const template = templates[Math.min(i, templates.length - 1)]
    const { leading, text: textRuns, trailing } = hfPictureRuns(template.runs)
    // the rewritten line is the accepted text: it must not inherit a tracked wrapper
    const { ins: _ins, del: _del, ...style } = textRuns.find((r) => !r.del) ?? textRuns[0] ?? {}
    return {
      ...template,
      runs: [...leading, ...(line === '' ? [] : [{ ...style, text: line }]), ...trailing],
    }
  })
  const nextParas: HfParagraph[] = []
  let ei = 0
  for (const p of paras) {
    if (p.cells) nextParas.push(p)
    else if (ei < edited.length) nextParas.push(edited[ei++])
  }
  nextParas.push(...edited.slice(ei))
  const nextText = edited.map((p) => p.runs.map((r) => r.text).join('')).join('')
  return { ...base, text: nextText, paras: nextParas }
}

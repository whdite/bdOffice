import type { RenderFill, RenderNode, RenderSlide } from '@genoffice/pptx-render'

/**
 * Every image a deck draws: pictures, picture fills, picture bullets and
 * backgrounds, through groups, tables and charts.
 */
export function collectSlideImageUrls(slides: readonly RenderSlide[]): Set<string> {
  const urls = new Set<string>()
  const addFillUrl = (fill: RenderFill | undefined) => {
    if (fill && fill.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
  }
  const addBulletUrls = (
    text: { lines: Array<{ runs: Array<{ image?: string }> }> } | undefined,
  ) => {
    for (const l of text?.lines ?? []) for (const r of l.runs) if (r.image) urls.add(r.image)
  }
  const walk = (nodes: readonly RenderNode[]) => {
    for (const n of nodes) {
      if (n.type === 'picture') {
        if (n.dataUrl) urls.add(n.dataUrl)
        addFillUrl(n.fill)
      }
      if (n.type === 'shape' || n.type === 'text') {
        if (n.fill) addFillUrl(n.fill)
        addBulletUrls(n.text)
      }
      if (n.type === 'chart') {
        addFillUrl(n.bgFill)
        addFillUrl(n.plotRect?.fill)
        for (const b of (n as { bars: Array<{ fill?: RenderFill }> }).bars)
          if (b.fill) addFillUrl(b.fill)
      }
      if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
      if (n.type === 'table' && Array.isArray(n.cells)) {
        addFillUrl(n.bgFill)
        for (const c of n.cells) {
          if (c.fill) addFillUrl(c.fill)
          addBulletUrls(c.text)
        }
      }
    }
  }
  for (const s of slides) {
    addFillUrl(s.background)
    walk(s.nodes)
  }
  return urls
}

/** Preserve order for priority decoding and deduplicate repeated slides in
 * custom shows. A far-away thumbnail must not pin the pages in between. */
export function imagePages(
  slides: readonly RenderSlide[],
  indices: Iterable<number | undefined>,
): RenderSlide[] {
  const result = new Set<RenderSlide>()
  for (const i of indices) if (i != null && slides[i]) result.add(slides[i]!)
  return [...result]
}
export function thumbBox(slide: RenderSlide, width: number) {
  return { width, height: (slide.heightPx * width) / slide.widthPx }
}

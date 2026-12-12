import type { PageSpec, SpecElement } from './page-spec'

import {
  getSlideLayout,
  getSlideTemplate,
  selectSlideTemplate,
  slideTemplateGuide,
  SLIDE_TEMPLATE_IDS,
  type SlideTemplateId,
} from './template-library'
import {
  getSlideResource,
  listVisualSlideTemplates,
  PPT_MASTER_EXAMPLE_TEMPLATES,
  PPT_MASTER_STYLE_EXAMPLES,
  type SlideVisualTheme,
  type VisualSlideTemplate,
} from './ppt-master-resources'
import type { UserSlideTemplate } from './user-template-contract'
export * from './template-library'
export * from './ppt-master-resources'
export * from './visual-theme'

export type DraftSlideTheme = SlideTemplateId

export function draftSlideTheme(topic: string): DraftSlideTheme {
  return selectSlideTemplate(topic)
}

export function draftSlideStyleGuide(theme: DraftSlideTheme): string {
  return slideTemplateGuide(theme)
}

interface Section {
  heading: string
  text: string
}

function contentString(value: unknown): string {
  return typeof value === 'string' ? value.trim() : ''
}

// CJK glyphs break individually. Keep Latin words together to leave room for
// PowerPoint's actual line breaks, and leave extra height for font fallback.
function lineFit(
  text: string,
  widthPx: number,
  sizePt: number,
): { lines: number; shortTail: boolean } {
  const limit = (widthPx - 12) / ((sizePt * 96) / 72)
  let lines = 0
  let shortTail = false
  for (const paragraph of text.split('\n')) {
    let line = 0
    let wrapped = false
    lines++
    for (const token of paragraph.match(/[A-Za-z0-9]{1,}|\s+|./gu) ?? []) {
      const width = [...token].reduce(
        (sum, ch) =>
          sum +
          (/[MW@%]/.test(ch)
            ? 1
            : /[A-Z]/.test(ch)
              ? 0.77
              : /[a-z\d]/.test(ch)
                ? 0.65
                : /[\s.,;:'"!|]/.test(ch)
                  ? 0.38
                  : 1.06),
        0,
      )
      if (width > limit) return { lines: Infinity, shortTail: false }
      if (line + width > limit) {
        lines++
        line = 0
        wrapped = true
      }
      line += width
    }
    if (
      wrapped &&
      line < limit * 0.25 &&
      /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(paragraph)
    )
      shortTail = true
  }
  return { lines, shortTail }
}

/** Turn the draft's text and layout role into editable native slide elements. */
export function renderDraftSlide(
  input: unknown,
  theme: DraftSlideTheme,
  allowedImages: readonly string[] = [],
): PageSpec | undefined {
  if (!input || typeof input !== 'object') return
  const raw = input as Record<string, unknown>
  const title = contentString(raw.title)
  const definition = getSlideLayout(raw.layout)
  const design = getSlideTemplate(theme)
  if (!definition || !design || !title || !Array.isArray(raw.sections)) return
  const layout = definition.id
  if (raw.sections.length < definition.minSections || raw.sections.length > definition.maxSections)
    return
  const sections: Section[] = []
  for (const section of raw.sections) {
    if (!section || typeof section !== 'object') return
    const heading = contentString(section.heading)
    const text = contentString(section.text)
    if (!heading && !text) return
    sections.push({ heading, text })
  }
  const c = design.palette
  const elements: SpecElement[] = []
  let cannotFit = false
  const rect = (x: number, y: number, w: number, h: number, fill: string) => {
    elements.push({ type: 'shape', shape: 'rect', x, y, w, h, fill })
  }
  const textBox = (
    text: string,
    x: number,
    y: number,
    w: number,
    h: number,
    sizePt: number,
    minPt: number,
    color: string,
    bold = false,
    align?: 'left' | 'center' | 'right',
  ) => {
    if (!text) return
    while (sizePt >= minPt && lineFit(text, w, sizePt).lines * sizePt * 1.92 + 6 > h) sizePt--
    if (sizePt < minPt) {
      cannotFit = true
      return
    }
    // Avoid leaving one or two CJK glyphs alone on a new line when a small
    // type-size adjustment can keep the preceding line intact.
    const fit = lineFit(text, w, sizePt)
    if (fit.shortTail) {
      const maxShrink = Math.max(4, Math.floor(sizePt / 6))
      for (
        let candidate = sizePt - 1;
        candidate >= Math.max(minPt, sizePt - maxShrink);
        candidate--
      ) {
        const smaller = lineFit(text, w, candidate)
        if (smaller.lines < fit.lines && !smaller.shortTail) {
          sizePt = candidate
          break
        }
      }
    }
    elements.push({
      type: 'text',
      x,
      y,
      w,
      h,
      valign: 'top',
      paragraphs: text.split('\n').map((line) => ({
        lineSpacingPct: 110,
        ...(align ? { align } : {}),
        runs: [{ text: line, sizePt, bold, color, font: design.font }],
      })),
    })
  }
  const joined = ({ heading, text }: Section) => [heading, text].filter(Boolean).join('\n')

  if (layout === 'cover' || layout === 'section' || layout === 'closing') {
    const cover = layout === 'cover' ? design.cover : layout === 'closing' ? 'center' : 'dark'
    const light = cover === 'editorial'
    const background = light ? c.paper : c.ink
    const centered = cover === 'center'
    const foreground = light ? c.ink : '#FFFFFF'
    const secondary = light ? c.body : c.pale
    const titleX = centered ? 150 : 84
    const titleWidth = cover === 'split' ? 778 : centered ? 980 : 1040
    if (cover === 'split') {
      rect(920, 0, 360, 720, c.accent)
      rect(920, 488, 360, 232, c.bright)
    } else if (centered) {
      rect(0, 660, 1280, 60, c.accent)
    } else if (light) {
      rect(1148, 0, 132, 720, c.pale)
      rect(84, 132, 144, 5, c.accent)
    } else {
      rect(84, 132, 184, 5, c.bright)
    }
    textBox(
      title,
      titleX,
      182,
      titleWidth,
      224,
      56,
      35,
      foreground,
      true,
      centered ? 'center' : 'left',
    )
    sections.forEach((section, i) =>
      textBox(
        joined(section),
        titleX,
        432 + 91 * i,
        titleWidth,
        84,
        23,
        17,
        secondary,
        false,
        centered ? 'center' : 'left',
      ),
    )
    return cannotFit ? undefined : { background, elements }
  }

  const dark = layout === 'summary'
  const bodyColor = dark ? c.pale : c.body
  const headingColor = dark ? c.bright : c.accent
  rect(76, 58, 68, 5, dark ? c.bright : c.accent)
  textBox(title, 76, 88, 1128, 106, 39, 28, dark ? '#FFFFFF' : c.ink, true)

  if (layout === 'agenda') {
    const rowHeight = Math.floor(432 / sections.length)
    sections.forEach((section, index) => {
      const y = 220 + index * rowHeight
      rect(76, y, 1128, 2, c.pale)
      textBox(
        String(index + 1).padStart(2, '0'),
        76,
        y + 12,
        66,
        rowHeight - 20,
        29,
        20,
        c.accent,
        true,
      )
      textBox(section.heading, 158, y + 12, 304, rowHeight - 20, 25, 18, c.ink, true)
      textBox(
        section.text,
        section.heading ? 480 : 158,
        y + 14,
        section.heading ? 724 : 1046,
        rowHeight - 24,
        22,
        17,
        c.body,
      )
    })
  } else if (layout === 'timeline' || layout === 'kpi') {
    const width = Math.floor((1128 - 24 * (sections.length - 1)) / sections.length)
    sections.forEach((section, index) => {
      const x = 76 + index * (width + 24)
      if (layout === 'timeline') {
        rect(x, 309, width + (index < sections.length - 1 ? 24 : 0), 3, c.accent)
        rect(x, 300, 20, 20, c.accent)
        textBox(section.heading, x, 232, width, 64, 25, 18, c.ink, true)
        textBox(section.text, x, 346, width, 255, 23, 17, c.body)
      } else {
        rect(x, 244, width, 378, c.pale)
        textBox(section.heading, x + 20, 275, width - 40, 135, 48, 24, c.accent, true)
        textBox(
          section.text,
          x + 20,
          section.heading ? 420 : 275,
          width - 40,
          section.heading ? 170 : 315,
          23,
          17,
          c.body,
        )
      }
    })
  } else if (layout === 'case-study') {
    const [main, ...evidence] = sections
    rect(76, 238, 520, 387, c.pale)
    textBox(main!.heading, 108, 268, 456, 90, 28, 19, c.ink, true)
    textBox(
      main!.text,
      108,
      main!.heading ? 370 : 268,
      456,
      main!.heading ? 224 : 326,
      24,
      18,
      c.body,
    )
    const height = Math.floor(382 / evidence.length)
    evidence.forEach((section, i) => {
      const y = 238 + i * height
      textBox(section.heading, 628, y + 12, 576, 74, 25, 19, c.accent, true)
      textBox(
        section.text,
        628,
        y + (section.heading ? 90 : 12),
        576,
        height - (section.heading ? 100 : 22),
        22,
        17,
        c.body,
      )
    })
  } else if (layout === 'quote') {
    const statement = sections[0]!
    rect(76, 238, 10, 375, c.accent)
    textBox(statement.text || statement.heading, 120, 244, 1050, 270, 38, 25, c.ink, true)
    if (statement.text) textBox(statement.heading, 120, 536, 1050, 72, 22, 17, c.accent)
  } else if (layout === 'compare' || layout === 'steps') {
    const steps = layout === 'steps'
    const gap = steps ? 24 : 32
    const width = Math.floor((1128 - gap * (sections.length - 1)) / sections.length)
    sections.forEach((section, index) => {
      const x = 76 + index * (width + gap)
      if (steps) {
        rect(x, 246, width, 3, c.accent)
        textBox(String(index + 1), x, 267, width, 66, 30, 27, c.accent, true)
      } else rect(x, 234, width, 397, index === 0 ? c.pale : c.warm)
      const inset = steps ? 0 : 38
      const headingY = steps ? 347 : 282
      const textY = section.heading ? headingY + 96 : headingY
      textBox(section.heading, x + inset, headingY, width - 2 * inset, 88, 27, 19, c.ink, true)
      textBox(section.text, x + inset, textY, width - 2 * inset, 599 - textY, 22, 17, c.body)
    })
  } else if (layout === 'photo') {
    const url = contentString(raw.image)
    if (!url || !allowedImages.includes(url)) return
    elements.push({ type: 'image', x: 622, y: 222, w: 582, h: 426, url })
    sections.forEach((section, i) => {
      const y = 244 + 201 * i
      textBox(section.heading, 76, y, 484, 78, 25, 19, c.ink, true)
      const offset = section.heading ? 81 : 0
      textBox(section.text, 76, y + offset, 484, 191 - offset, 22, 17, c.body)
    })
  } else if (layout === 'practice') {
    const [task, ...details] = sections
    rect(76, 224, 1128, 218, c.pale)
    textBox(joined(task!), 116, 267, 1048, 128, 29, 20, c.ink, true)
    details.forEach((section, i) =>
      textBox(joined(section), 116, 454 + 78 * i, 1048, 74, 21, 16, c.body),
    )
  } else {
    const rowHeight = Math.min(146, Math.floor(435 / sections.length))
    sections.forEach((section, i) => {
      const y = 220 + i * rowHeight
      rect(76, y, 1128, 2, dark ? c.accent : c.pale)
      textBox(section.heading, 76, y + 16, 285, rowHeight - 24, 25, 19, headingColor, true)
      const bodyX = section.heading ? 397 : 76
      const bodyW = section.heading ? 807 : 1128
      textBox(section.text, bodyX, y + 16, bodyW, rowHeight - 24, 23, 17, bodyColor)
    })
  }
  return cannotFit ? undefined : { background: dark ? c.ink : c.paper, elements }
}

export type VisualTemplateLayer = 'base' | 'style' | 'design'
export interface TemplateLayerSelection {
  baseId: string | null
  styleId: string | null
  designId: string | null
}
export const EMPTY_TEMPLATE_LAYERS: TemplateLayerSelection = {
  baseId: null,
  styleId: null,
  designId: null,
}
export interface LayeredVisualTemplate extends Omit<VisualSlideTemplate, 'kind' | 'fit'> {
  kind: VisualSlideTemplate['kind'] | 'builtin' | 'style' | 'example' | 'user'
  fit: VisualSlideTemplate['fit'] | 'source'
  layer: VisualTemplateLayer
  nameZh?: string
  category?: string
  exampleTitle?: string
  coverPageId: string
  theme?: SlideVisualTheme
  sourcePath?: string
}

export function userTemplateReference(template: UserSlideTemplate): LayeredVisualTemplate {
  const pages = template.layouts.map((layout) => ({
    id: template.id + '/' + layout.id,
    name: layout.name,
    previewAvailable: true,
  }))
  return {
    id: template.id,
    name: template.name,
    description: template.format.toUpperCase(),
    kind: 'user',
    layer: 'base',
    canvas: template.canvas,
    fit: 'source',
    pages,
    pageCount: pages.length,
    coverPageId:
      pages[template.layouts.findIndex((layout) => layout.role === 'cover')]?.id ?? pages[0]!.id,
  }
}
export type TemplateChoiceSummary = Pick<
  LayeredVisualTemplate,
  'id' | 'name' | 'nameZh' | 'kind' | 'canvas' | 'fit'
>
/** Lightweight, file-like template attachment. No thumbnail, SVG or template
 * source contents are included in the prompt or chat history. */
export interface VisualTemplateReference extends TemplateChoiceSummary {
  layer: VisualTemplateLayer
}
export const MAX_VISUAL_TEMPLATE_REFS = 24
export function toVisualTemplateReference(item: LayeredVisualTemplate): VisualTemplateReference {
  return {
    id: item.id,
    layer: item.layer,
    name: item.name,
    ...(item.nameZh ? { nameZh: item.nameZh } : {}),
    kind: item.kind,
    canvas: item.canvas,
    fit: item.fit,
  }
}
export interface ResolvedTemplateLayers {
  base: TemplateChoiceSummary | null
  style: TemplateChoiceSummary | null
  design: TemplateChoiceSummary | null
  layoutResourceId?: string
  builtinTemplateId?: SlideTemplateId
  userTemplateId?: string
  resourceIds: string[]
  visualTheme?: SlideVisualTheme
  references: VisualTemplateReference[]
  supplementalBuiltinIds?: SlideTemplateId[]
}

let layeredCatalogue: Promise<Record<VisualTemplateLayer, LayeredVisualTemplate[]>> | undefined
export function listVisualTemplateLayers() {
  return (layeredCatalogue ??= (async () => {
    const native: LayeredVisualTemplate[] = (await listVisualSlideTemplates()).map((t) => ({
      ...t,
      layer: 'base',
      coverPageId: t.pages[0]!.id,
      category: t.kind === 'deck' ? 'brand' : 'layout',
    }))
    const builtin: LayeredVisualTemplate[] = SLIDE_TEMPLATE_IDS.map((id) => {
      const t = getSlideTemplate(id)!
      const pages = t.preferredLayouts.map((role) => {
        const layout = getSlideLayout(role)!
        return { id: `builtin:${id}/${role}`, name: layout.name, previewAvailable: true }
      })
      return {
        id: `builtin:${id}`,
        kind: 'builtin',
        layer: 'base',
        name: t.name,
        nameZh: t.nameZh,
        category: 'builtin',
        description: t.description,
        pageCount: pages.length,
        pages,
        canvas: { width: 1280, height: 720 },
        fit: 'native-16:9',
        coverPageId: pages.find((p) => p.id.endsWith('/cover'))?.id ?? pages[0]!.id,
      }
    })
    const designs: LayeredVisualTemplate[] = PPT_MASTER_EXAMPLE_TEMPLATES.map((t) => ({
      ...t,
      layer: 'design',
      description: `${t.name} · ${t.pageCount} reusable example-derived layouts`,
    }))
    const styles: LayeredVisualTemplate[] = []
    for (const [id, exampleId] of Object.entries(PPT_MASTER_STYLE_EXAMPLES)) {
      const example = designs.find((t) => t.id === exampleId)
      const detail = await getSlideResource(id)
      if (!example || !detail || !('description' in detail))
        throw new Error('Missing visual style example: ' + id)
      styles.push({
        id,
        kind: 'style',
        layer: 'style',
        name: detail.name,
        description: detail.description,
        category: example.category,
        exampleTitle: example.exampleTitle,
        canvas: example.canvas,
        fit: example.fit,
        pages: example.pages,
        pageCount: example.pageCount,
        coverPageId: example.coverPageId,
        theme: example.theme,
        sourcePath: example.sourcePath,
      })
    }
    return { base: [...native, ...builtin], style: styles, design: designs }
  })())
}

/** The layers are independently selected. An explicit base owns geometry;
 * otherwise a selected case owns geometry. Explicit style outranks case
 * styling, while a case can still supply supplementary native page layouts. */
export async function resolveVisualTemplateLayers(
  selection: TemplateLayerSelection,
  userTemplates: readonly UserSlideTemplate[] = [],
): Promise<ResolvedTemplateLayers | null> {
  const library = await listVisualTemplateLayers()
  const base = selection.baseId
    ? [...library.base, ...userTemplates.map(userTemplateReference)].find(
        (t) => t.id === selection.baseId,
      )
    : undefined
  const style = selection.styleId
    ? library.style.find((t) => t.id === selection.styleId)
    : undefined
  const design = selection.designId
    ? library.design.find((t) => t.id === selection.designId)
    : undefined
  if (
    (selection.baseId && !base) ||
    (selection.styleId && !style) ||
    (selection.designId && !design)
  )
    return null
  return resolveVisualTemplateReferences(
    [base?.id, style?.id, design?.id].filter((id): id is string => !!id),
    userTemplates,
  )
}

/** Resolve several user-attached references in their chosen order. First in
 * each layer is primary; further references are supplementary, never an
 * implicit override of the user's selected geometry or palette. */
export async function resolveVisualTemplateReferences(
  ids: readonly string[],
  userTemplates: readonly UserSlideTemplate[] = [],
): Promise<ResolvedTemplateLayers | null> {
  const library = await listVisualTemplateLayers()
  const all = [
    ...library.base,
    ...library.style,
    ...library.design,
    ...userTemplates.map(userTemplateReference),
  ]
  const unique = [...new Set(ids)]
  if (unique.length > MAX_VISUAL_TEMPLATE_REFS) return null
  const selected = unique.map((id) => all.find((t) => t.id === id))
  if (selected.some((t) => !t)) return null
  const items = selected as LayeredVisualTemplate[]
  const references = items.map(toVisualTemplateReference)
  const base = items.find((t) => t.layer === 'base')
  const style = items.find((t) => t.layer === 'style')
  const design = items.find((t) => t.layer === 'design')
  const summary = (t: LayeredVisualTemplate | undefined): TemplateChoiceSummary | null =>
    t ? toVisualTemplateReference(t) : null
  const builtinTemplateId =
    base?.kind === 'builtin' ? getSlideTemplate(base.id.slice('builtin:'.length))?.id : undefined
  const userTemplateId = base?.kind === 'user' ? base.id : undefined
  const layoutResourceId =
    base && (base.kind === 'layout' || base.kind === 'deck')
      ? base.id
      : !base
        ? design?.id
        : undefined
  const resourceIds = [
    ...new Set(
      [
        layoutResourceId,
        style?.id,
        design?.id,
        ...items.filter((t) => t.kind !== 'builtin' && t.kind !== 'user').map((t) => t.id),
      ].filter((v): v is string => !!v),
    ),
  ]
  const visualTheme = style?.theme ?? design?.theme
  const supplementalBuiltinIds = items
    .filter((t) => t.kind === 'builtin' && t.id !== base?.id)
    .flatMap((t) => {
      const id = getSlideTemplate(t.id.slice('builtin:'.length))?.id
      return id ? [id] : []
    })
  return {
    base: summary(base),
    style: summary(style),
    design: summary(design),
    resourceIds,
    references,
    ...(supplementalBuiltinIds.length ? { supplementalBuiltinIds } : {}),
    ...(layoutResourceId ? { layoutResourceId } : {}),
    ...(builtinTemplateId ? { builtinTemplateId } : {}),
    ...(userTemplateId ? { userTemplateId } : {}),
    ...(visualTheme ? { visualTheme } : {}),
  }
}

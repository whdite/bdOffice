import { createHash } from 'node:crypto'
import {
  addElement,
  cleanupSupersededSlideResources,
  deleteSlide,
  duplicateSlide,
  getSlideHidden,
  insertSlideWithLayout,
  listSlideLayouts,
  moveSlide,
  openPptx,
  parseMasterPart,
  patchSlideXml,
  relsPathFor,
  removeRelationshipAndCollectOwnedTarget,
  resolveTarget,
  savePptx,
  setElementTextBodyProps,
  type LayoutPlaceholder,
  type OpenedPptx,
  type PackageArchive,
  type Slide,
  type SlideElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, EMU_PER_PX_96 } from '@genoffice/pptx-render'
import { auditSlideFindings } from './layout-audit'
import { addPageSpecElements, parsePageSpecObject, type BuildPageDeps } from './page-spec'
import type {
  UserSlideTemplate,
  UserTemplateLayout,
  UserTemplatePage,
  UserTemplateRole,
  UserTemplateSlot,
  UserTemplateVerification,
} from './user-template-contract'

export const MAX_USER_TEMPLATE_BYTES = 50 * 1024 * 1024
export const MAX_USER_TEMPLATE_PAGES = 200
const PRESENTATION = 'ppt/presentation.xml'
const CONTENT_TYPES = '[Content_Types].xml'
const PRESENTATION_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'
const TEMPLATE_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml'
const BRAND_NAME =
  /(?:^|[\s_-])(?:logo|brand|fixed|header|footer)(?:$|[\s_-])|标志|徽标|品牌|固定|页眉|页脚|頁眉|頁腳/i
const FUNCTIONAL_PLACEHOLDER = /^(?:dt|ftr|hdr|sldNum)$/
const ROLE = new Set(['cover', 'section', 'content', 'data', 'closing'])

type Box = UserTemplateSlot['box']
type Slot = UserTemplateSlot & { elementIndex?: number; placeholder?: LayoutPlaceholder }
interface Variant {
  layout: UserTemplateLayout
  layoutPath: string
  preview: Slide
  sourceSlidePath?: string
  slots: Slot[]
  fixed: Set<number>
}

export interface OpenUserTemplate {
  opened: OpenedPptx
  template: UserSlideTemplate
  variants: Map<string, Variant>
}

function hash(bytes: string | Uint8Array) {
  return createHash('sha256').update(bytes).digest('hex')
}

function textOf(el: SlideElement): string {
  if (el.type !== 'text' && el.type !== 'shape') return ''
  return (
    el.text?.paragraphs
      .map((p) => p.runs.map((r) => r.text).join(''))
      .join('\n')
      .trim() ?? ''
  )
}

function frameOf(el: SlideElement): Box {
  const { x, y, cx, cy } = el.transform.offset
  return {
    x: x / EMU_PER_PX_96,
    y: y / EMU_PER_PX_96,
    w: cx / EMU_PER_PX_96,
    h: cy / EMU_PER_PX_96,
  }
}

function inCanvas(box: Box, canvas: UserSlideTemplate['canvas']) {
  return (
    box.w > 1 &&
    box.h > 1 &&
    box.x >= -0.1 &&
    box.y >= -0.1 &&
    box.x + box.w <= canvas.width + 0.1 &&
    box.y + box.h <= canvas.height + 0.1
  )
}

function placeholderType(el: SlideElement): string | undefined {
  return el.placeholder ?? (/<p:ph\b/.test(el.anchor.originalXml) ? 'obj' : undefined)
}

function placeholderKind(type: string | undefined): UserTemplateSlot['kind'] {
  if (type === 'pic' || type === 'media') return 'image'
  if (type === 'chart') return 'chart'
  if (type === 'tbl') return 'table'
  return 'text'
}

function layoutRole(name: string, type: string, slots: Slot[]): UserTemplateRole {
  if (/closing|thank.you|结束|結束|致谢|致謝|封底/i.test(name)) return 'closing'
  if (type === 'secHead' || /section|章节|章節/i.test(name)) return 'section'
  if (type === 'title' || /cover|title slide|封面/i.test(name)) return 'cover'
  if (slots.some((s) => s.kind === 'chart' || s.kind === 'table')) return 'data'
  return 'content'
}

function recurringKey(el: SlideElement, archive: PackageArchive): string | undefined {
  const value = el.type === 'picture' ? archive.readBytes(el.mediaRef) : textOf(el)
  if (!value || !value.length || placeholderType(el)) return
  const box = frameOf(el)
  return [el.type, hash(value), box.x, box.y, box.w, box.h]
    .map((v) => (typeof v === 'number' ? Math.round(v / 3) : v))
    .join('|')
}

function fixedSampleElement(
  el: SlideElement,
  archive: PackageArchive,
  repeats: ReadonlyMap<string, number>,
  canvas: UserSlideTemplate['canvas'],
): boolean {
  const ph = placeholderType(el)
  if (ph) return FUNCTIONAL_PLACEHOLDER.test(ph)
  if (el.redact) return false
  if (BRAND_NAME.test(el.name ?? '') && ['text', 'shape', 'group', 'picture'].includes(el.type))
    return true
  if (el.type === 'shape' && !textOf(el)) return true
  if (el.anchor.originalXml.startsWith('<p:cxnSp')) return true
  const key = recurringKey(el, archive)
  if (!key || (repeats.get(key) ?? 0) < 2) return false
  const box = frameOf(el)
  return (
    box.h <= canvas.height * 0.18 &&
    (box.y <= canvas.height * 0.14 || box.y + box.h >= canvas.height * 0.86)
  )
}

function makeSlots(
  slide: Slide,
  fromLayout: boolean,
  fixed: Set<number>,
  canvas: UserSlideTemplate['canvas'],
): Slot[] {
  const candidates: Slot[] = []
  for (const [elementIndex, el] of slide.elements.entries()) {
    const ph = placeholderType(el)
    if (fixed.has(elementIndex) || el.redact || (fromLayout && !ph)) continue
    const kind = ph
      ? placeholderKind(ph)
      : el.type === 'picture'
        ? 'image'
        : el.type === 'chart' || el.type === 'table'
          ? el.type
          : 'text'
    if (kind === 'text' && ((el.type !== 'text' && el.type !== 'shape') || !el.text)) continue
    const box = frameOf(el)
    if (!inCanvas(box, canvas)) continue
    const { x, y, cx, cy } = el.transform.offset
    const idx =
      /\bidx=["']([^"']*)["']/.exec(/<p:ph\b[^>]*>/.exec(el.anchor.originalXml)?.[0] ?? '')?.[1] ??
      ''
    const slot: Slot = {
      id: '',
      kind,
      box,
      ...(kind === 'text'
        ? {
            role:
              ph === 'title' || ph === 'ctrTitle'
                ? 'title'
                : ph === 'subTitle'
                  ? 'subtitle'
                  : 'body',
          }
        : {}),
      ...(fromLayout && ph && kind === 'text'
        ? { placeholder: { type: ph, idx, x, y, cx, cy, hint: '' } }
        : {}),
      ...(!fromLayout ? { elementIndex } : {}),
    }
    candidates.push(slot)
  }
  candidates.sort((a, b) => a.box.y - b.box.y || a.box.x - b.box.x)
  const firstText = candidates.find((s) => s.kind === 'text')
  if (!candidates.some((s) => s.role === 'title')) {
    if (firstText?.box.y !== undefined && firstText.box.y <= canvas.height * 0.3 && !fromLayout)
      firstText.role = 'title'
    else
      candidates.unshift({
        id: '',
        kind: 'text',
        role: 'title',
        box: {
          x: canvas.width * 0.08,
          y: canvas.height * 0.065,
          w: canvas.width * 0.84,
          h: canvas.height * 0.115,
        },
      })
  }
  if (!candidates.some((s) => s.role === 'body' || s.role === 'subtitle')) {
    const title = candidates.find((s) => s.role === 'title')!
    const top = Math.min(
      canvas.height * 0.6,
      Math.max(canvas.height * 0.24, title.box.y + title.box.h + 8),
    )
    candidates.push({
      id: '',
      kind: 'text',
      role: 'body',
      box: {
        x: canvas.width * 0.08,
        y: top,
        w: canvas.width * 0.84,
        h: canvas.height * 0.92 - top,
      },
    })
  }
  const counts = new Map<string, number>()
  for (const slot of candidates) {
    const base = slot.role ?? slot.kind
    const count = (counts.get(base) ?? 0) + 1
    counts.set(base, count)
    slot.id = count === 1 ? base : base + '-' + count
    if (slot.kind === 'text') {
      const font = slot.role === 'title' ? 32 : 18
      slot.suggestedCharacters = Math.max(
        8,
        Math.floor(slot.box.w / font) * Math.max(1, Math.floor(slot.box.h / (font * 1.7))),
      )
    }
  }
  return candidates
}

function validLayoutChain(archive: PackageArchive, layoutPath: string): boolean {
  return [...archive.readRels(layoutPath).values()].some(
    (rel) =>
      rel.type.endsWith('/slideMaster') && archive.has(resolveTarget(layoutPath, rel.target)),
  )
}

export async function openUserTemplate(
  bytes: Uint8Array,
  metadata: Pick<UserSlideTemplate, 'name' | 'format' | 'importedAt'>,
): Promise<OpenUserTemplate> {
  if (bytes.byteLength > MAX_USER_TEMPLATE_BYTES) throw new Error('The template exceeds 50 MB.')
  const opened = await openPptx(bytes)
  const { archive, deck } = opened
  const contentTypes = archive.readText(CONTENT_TYPES) ?? ''
  const mime = metadata.format === 'potx' ? TEMPLATE_TYPE : PRESENTATION_TYPE
  const presentationOverride = contentTypes.match(
    /<Override\b[^>]*\bPartName=["']\/ppt\/presentation\.xml["'][^>]*>/,
  )?.[0]
  if (
    !presentationOverride?.includes('"' + mime + '"') &&
    !presentationOverride?.includes("'" + mime + "'")
  )
    throw new Error('Choose a valid PowerPoint .pptx presentation or .potx template.')
  if (deck.slides.length > MAX_USER_TEMPLATE_PAGES)
    throw new Error('The template contains more than 200 source slides.')
  const { cx, cy } = deck.size
  if ([cx, cy].some((side) => side < 914400 || side > 51206400))
    throw new Error('The template has an unsupported slide size.')
  const canvas = { width: cx / EMU_PER_PX_96, height: cy / EMU_PER_PX_96 }
  const variants = new Map<string, Variant>()
  const sourceLayouts = listSlideLayouts(archive).filter((l) => validLayoutChain(archive, l.path))
  const repeats = new Map<string, number>()
  for (const slide of deck.slides) {
    if (getSlideHidden(slide)) continue
    const keys = new Set(slide.elements.map((el) => recurringKey(el, archive)))
    for (const key of keys) if (key) repeats.set(key, (repeats.get(key) ?? 0) + 1)
  }
  const registerVariant = (
    id: string,
    name: string,
    layoutPath: string,
    preview: Slide,
    source: 'layout' | 'slide',
    type: string,
    role?: UserTemplateRole,
  ) => {
    const fixed = new Set<number>()
    if (source === 'slide')
      preview.elements.forEach((el, index) => {
        if (fixedSampleElement(el, archive, repeats, canvas)) fixed.add(index)
      })
    const slots = makeSlots(preview, source === 'layout', fixed, canvas)
    const layout: UserTemplateLayout = {
      id,
      name,
      source,
      role: role ?? layoutRole(name, type, slots),
      fixedElements:
        fixed.size +
        (preview.decorations?.length ?? 0) +
        (source === 'layout' ? preview.elements.filter((el) => !placeholderType(el)).length : 0),
      slots: slots.map(({ elementIndex: _element, placeholder: _ph, ...contract }) => contract),
    }
    variants.set(id, {
      layout,
      layoutPath,
      preview,
      slots,
      fixed,
      ...(source === 'slide' ? { sourceSlidePath: preview.path } : {}),
    })
  }
  for (const [index, slide] of deck.slides.entries()) {
    if (metadata.format !== 'pptx' || getSlideHidden(slide)) continue
    const layout = sourceLayouts.find(
      (l) => l.path === archive.resolveSlideChain(slide.path).layoutPath,
    )
    if (!layout) continue
    const role =
      index === 0 ? 'cover' : index === deck.slides.length - 1 && index >= 2 ? 'closing' : undefined
    registerVariant(
      'slide-' + (index + 1),
      layout.name + ' · ' + (index + 1),
      layout.path,
      slide,
      'slide',
      layout.layoutType,
      role,
    )
  }
  for (const [index, layout] of sourceLayouts.entries()) {
    const preview = parseMasterPart(archive, layout.path)
    if (preview)
      registerVariant(
        'layout-' + (index + 1),
        layout.name,
        layout.path,
        preview,
        'layout',
        layout.layoutType,
      )
  }
  if (!variants.size)
    throw new Error('The file does not contain a usable PowerPoint slide master and layout.')
  return {
    opened,
    variants,
    template: {
      ...metadata,
      id: 'user:' + archive.originalHash,
      size: { cx, cy },
      canvas,
      layouts: [...variants.values()].map((v) => v.layout),
    },
  }
}

function textValue(value: unknown): string | undefined {
  if (typeof value === 'string') return value.trim()
  if (Array.isArray(value) && value.every((v) => typeof v === 'string'))
    return value.join('\n').trim()
  return undefined
}

function chooseVariant(
  source: OpenUserTemplate,
  page: UserTemplatePage,
  index: number,
  count: number,
) {
  if (page.layoutId) {
    const variant = source.variants.get(page.layoutId)
    if (!variant) throw new Error('Unknown template layout ' + page.layoutId + '.')
    return variant
  }
  const role =
    page.role ??
    (index === 0 && count > 1 ? 'cover' : index === count - 1 && count > 2 ? 'closing' : 'content')
  const ids = Object.keys(page.slots ?? {})
  const variants = [...source.variants.values()].filter((v) =>
    ids.every((id) => v.slots.some((s) => s.id === id)),
  )
  const matching = variants.filter((v) => v.layout.role === role)
  const choices = matching.length ? matching : variants.filter((v) => v.layout.role === 'content')
  const preferred = choices.length ? choices : variants
  const variant = preferred[(role === 'content' ? Math.max(0, index - 1) : 0) % preferred.length]
  if (!variant) throw new Error('No layout has the requested content slots.')
  return variant
}

function frameInEmu(box: Box) {
  return {
    x: Math.round(box.x * EMU_PER_PX_96),
    y: Math.round(box.y * EMU_PER_PX_96),
    cx: Math.round(box.w * EMU_PER_PX_96),
    cy: Math.round(box.h * EMU_PER_PX_96),
  }
}

function putText(slide: Slide, slot: Slot, value: string, element?: SlideElement): TextElement {
  if (element && (element.type === 'text' || element.type === 'shape') && element.text) {
    const style = element.text.paragraphs[0]
    const sample = style?.runs.find((r) => r.text) ?? style?.runs[0]
    const run = { ...sample }
    delete run.rawXml
    delete run.hyperlink
    delete run.hyperlinkRId
    delete run.hyperlinkAction
    delete run.hyperlinkTooltip
    delete run.field
    delete run.paraMark
    delete run.redact
    element.text.paragraphs = value.split(/\r?\n/).map((text) => ({
      ...style,
      runs: [{ ...run, text }],
    }))
    element.dirty = true
    element.textMoved = true
    return element
  }
  return addElement(slide, {
    kind: 'textbox',
    offset: frameInEmu(slot.box),
    paragraphs: value.split(/\r?\n/).map((text) => ({
      runs: [{ text, fontSize: slot.role === 'title' ? 32 : 18, bold: slot.role === 'title' }],
    })),
    bodyPr: { wrap: 'square', anchor: 't', insetsEmu: { l: 0, r: 0, t: 0, b: 0 } },
  })
}

function overflow(slide: Slide, opened: OpenedPptx, deps: BuildPageDeps, el?: TextElement) {
  const sample = el ? { ...slide, elements: [el], decorations: [] } : slide
  const render = buildRenderSlide(sample, opened.deck.size, {
    fitWidthPx: opened.deck.size.cx / EMU_PER_PX_96,
    metrics: deps.fontMetrics,
  })
  const findings = auditSlideFindings(render).filter(
    (f) =>
      f.code === 'text_overflow' ||
      f.code === 'text_overflow_width' ||
      f.code === 'off_slide' ||
      f.code === 'out_of_bounds',
  )
  return (
    findings.length > 0 ||
    render.nodes.some(
      (node) =>
        node.type === 'table' &&
        node.cells.some(({ text, w, h }) => {
          if (!text) return false
          const { insets, lines, contentHeight } = text
          return (
            contentHeight > h - insets.t - insets.b + 2 ||
            lines.some((line) =>
              line.runs.some((run) => run.x + run.widthPx > w - insets.l - insets.r + 2),
            )
          )
        }),
    )
  )
}

function fitFrame(slide: Slide, opened: OpenedPptx, el: TextElement, deps: BuildPageDeps): boolean {
  if (el.text?.autofit !== 'resize' && !overflow(slide, opened, deps, el)) return false
  setElementTextBodyProps(slide, el.id, { autofit: 'none', wrap: true })
  if (!overflow(slide, opened, deps, el)) return true
  const runs = el.text?.paragraphs.flatMap((p) => p.runs) ?? []
  const sizes = runs.map((r) => r.fontSize ?? 18)
  for (const factor of [0.92, 0.84, 0.76, 0.68]) {
    for (const [i, run] of runs.entries()) {
      const size = sizes[i]!
      run.fontSize = Math.round(Math.max(Math.min(size, 11), size * factor) * 10) / 10
      run.fontSizeImplicit = false
    }
    el.dirty = true
    if (!overflow(slide, opened, deps, el)) return true
  }
  throw new Error(
    'The text does not fit the template frame. Use a shorter passage or a layout with a larger slot.',
  )
}

function partHashes(archive: PackageArchive, root: string): Map<string, string> {
  const parts = new Map<string, string>()
  const pending = [root]
  while (pending.length) {
    const path = pending.pop()!
    if (parts.has(path)) continue
    const bytes = archive.readBytes(path)
    if (!bytes) continue
    parts.set(path, hash(bytes))
    const rels = archive.readBytes(relsPathFor(path))
    if (rels) parts.set(relsPathFor(path), hash(rels))
    for (const rel of archive.readRels(path).values()) {
      if (rel.targetMode !== 'External' && !rel.type.endsWith('/slide'))
        pending.push(resolveTarget(path, rel.target))
    }
  }
  return parts
}

function stripSourceMetadata(archive: PackageArchive) {
  const rootRels = relsPathFor('')
  const rels = archive.readText(rootRels)
  if (rels)
    archive.entries.set(
      rootRels,
      Buffer.from(
        rels.replace(/<Relationship\b[^>]*\bTarget=["']\/?docProps\/[^"']+["'][^>]*\/>/g, ''),
      ),
    )
  const ct = archive.readText(CONTENT_TYPES)!
  archive.entries.set(
    CONTENT_TYPES,
    Buffer.from(
      ct
        .replace(TEMPLATE_TYPE, PRESENTATION_TYPE)
        .replace(/<Override\b[^>]*\bPartName=["']\/docProps\/[^"']+["'][^>]*\/>/g, ''),
    ),
  )
  for (const key of archive.entries.keys())
    if (key.startsWith('docProps/')) archive.entries.delete(key)
  const pres = archive.readText(PRESENTATION)!
  archive.entries.set(
    PRESENTATION,
    Buffer.from(
      pres
        .replace(/<p:custShowLst\b[^>]*>[\s\S]*?<\/p:custShowLst>/g, '')
        .replace(/<p14:sectionLst\b[^>]*>[\s\S]*?<\/p14:sectionLst>/g, ''),
    ),
  )
  for (const rel of archive.readRels(PRESENTATION).values()) {
    if (/(?:\/commentAuthors|\/commentAuthor|\/tags)$/.test(rel.type))
      removeRelationshipAndCollectOwnedTarget(archive, PRESENTATION, rel.id)
  }
}

function fixedPartHashes(archive: PackageArchive, slide: Slide, fixed: SlideElement[]) {
  const parts = new Map<string, string>()
  const xml = fixed.map((el) => el.anchor.originalXml).join('\n') + slide.bodyPrefix
  for (const rel of archive.readRels(slide.path).values()) {
    if (rel.targetMode === 'External' || !xml.includes('"' + rel.id + '"')) continue
    const path = resolveTarget(slide.path, rel.target)
    const bytes = archive.readBytes(path)
    if (bytes) parts.set(path, hash(bytes))
  }
  return parts
}

export async function buildUserTemplateDeck(
  source: OpenUserTemplate,
  pages: readonly UserTemplatePage[],
  deps: BuildPageDeps,
  signal?: AbortSignal,
): Promise<{ bytes: Uint8Array; verification: UserTemplateVerification; warnings: string[] }> {
  if (!Array.isArray(pages) || !pages.length || pages.length > MAX_USER_TEMPLATE_PAGES)
    throw new Error('Supply 1–200 slides for the template.')
  const { opened, template } = source
  const originalSlides = new Set(opened.deck.slides.map((s) => s.path))
  const receipts: UserTemplateVerification['pages'] = []
  const proof: Array<{
    path: string
    layout: string
    fixedParts: Map<string, string>
    fixed: string[]
    text: string[]
    mediaFrames: Array<{ type: 'picture' | 'chart' | 'table'; box: Box }>
  }> = []
  const layouts = new Map<string, Map<string, string>>()
  const warnings: string[] = []
  stripSourceMetadata(opened.archive)
  for (const [index, page] of pages.entries()) {
    signal?.throwIfAborted()
    try {
      if (
        !page ||
        typeof page.title !== 'string' ||
        !page.title.trim() ||
        page.title.length > 300 ||
        (page.brief !== undefined &&
          (typeof page.brief !== 'string' || page.brief.length > 6000)) ||
        (page.role !== undefined && !ROLE.has(page.role)) ||
        (page.slots !== undefined &&
          (!page.slots || typeof page.slots !== 'object' || Array.isArray(page.slots)))
      )
        throw new Error('Provide a title, slide-ready brief and valid slot values.')
      const variant = chooseVariant(source, page, index, pages.length)
      if (!layouts.has(variant.layoutPath))
        layouts.set(variant.layoutPath, partHashes(opened.archive, variant.layoutPath))
      const originalIndex = opened.deck.slides.findIndex((s) => s.path === variant.sourceSlidePath)
      const placeholders = variant.slots.flatMap((s) => (s.placeholder ? [s.placeholder] : []))
      const slide = variant.sourceSlidePath
        ? duplicateSlide(opened, originalIndex)
        : insertSlideWithLayout(
            opened,
            opened.deck.slides.length - 1,
            variant.layoutPath,
            placeholders,
          )
      if (!slide) throw new Error('Could not instantiate the native template layout.')
      const at = opened.deck.slides.indexOf(slide)
      if (
        at < opened.deck.slides.length - 1 &&
        !moveSlide(opened, at, opened.deck.slides.length - 1)
      )
        throw new Error('Could not place the generated slide.')
      const slideIndex = opened.deck.slides.length - 1
      const previousXml = patchSlideXml(slide)
      const all = [...slide.elements]
      const fixed = all.filter((_, i) => variant.fixed.has(i))
      const fixedParts = fixedPartHashes(opened.archive, slide, fixed)
      for (const rel of opened.archive.readRels(slide.path).values()) {
        if (/(?:\/comments?|\/threadedComment|\/notesSlide|\/tags)$/.test(rel.type))
          removeRelationshipAndCollectOwnedTarget(opened.archive, slide.path, rel.id)
      }
      slide.bodySuffix = slide.bodySuffix.replace(/<p:timing\b[^>]*>[\s\S]*?<\/p:timing>/g, '')
      slide.elements = [...fixed]
      slide.structureDirty = true
      const bodySlots = variant.slots.filter((s) => s.role === 'body' || s.role === 'subtitle')
      const provided = page.slots ?? {}
      const unknown = Object.keys(provided).find((id) => !variant.slots.some((s) => s.id === id))
      if (unknown)
        throw new Error('Unknown slot ' + unknown + ' for layout ' + variant.layout.id + '.')
      const freeBody = bodySlots.filter((s) => !Object.hasOwn(provided, s.id))
      const paragraphs =
        page.brief
          ?.trim()
          .split(/\r?\n+/)
          .filter(Boolean) ?? []
      const text: string[] = []
      let fittedFrames = 0
      const media = []
      const mediaFrames: (typeof proof)[number]['mediaFrames'] = []
      for (const slot of variant.slots) {
        const own = Object.hasOwn(provided, slot.id)
        const value = own ? provided[slot.id] : undefined
        if (slot.kind === 'text') {
          const i = freeBody.indexOf(slot)
          const implicit =
            i < 0 || !freeBody.length
              ? ''
              : paragraphs
                  .slice(
                    Math.ceil((paragraphs.length * i) / freeBody.length),
                    Math.ceil((paragraphs.length * (i + 1)) / freeBody.length),
                  )
                  .join('\n')
          const content =
            slot.id === 'title' ? page.title.trim() : own ? textValue(value) : implicit
          if (content === undefined || content.length > 6000)
            throw new Error('Invalid text for slot ' + slot.id + '.')
          if (!content) continue
          const element =
            slot.elementIndex !== undefined
              ? all[slot.elementIndex]
              : slot.placeholder
                ? all[placeholders.indexOf(slot.placeholder)]
                : undefined
          if (element) slide.elements.push(element)
          const filled = putText(slide, slot, content, element)
          fittedFrames += Number(fitFrame(slide, opened, filled, deps))
          text.push(content)
        } else if (own && value !== null) {
          const data = typeof value === 'string' && slot.kind === 'image' ? { url: value } : value
          if (!data || typeof data !== 'object' || Array.isArray(data))
            throw new Error('Invalid value for slot ' + slot.id + '.')
          media.push({
            ...(slot.kind === 'chart' ? { kind: 'bar' } : {}),
            ...data,
            ...slot.box,
            type: slot.kind,
          })
          mediaFrames.push({ type: slot.kind === 'image' ? 'picture' : slot.kind, box: slot.box })
        }
      }
      cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
      if (media.length) {
        const parsed = parsePageSpecObject(
          { elements: media },
          template.canvas.width,
          template.canvas.height,
        )
        if (!parsed.ok || parsed.spec.elements.length !== media.length)
          throw new Error(
            parsed.ok ? 'Some template slot values could not be rendered.' : parsed.error,
          )
        const result = await addPageSpecElements(opened, slideIndex, parsed.spec, deps)
        if (result.imageFailures.length)
          throw new Error('An image for a template slot could not be loaded.')
        warnings.push(...parsed.warnings, ...result.imageWarnings)
      }
      proof.push({
        path: slide.path,
        layout: variant.layoutPath,
        fixedParts,
        fixed: fixed.map((el) => hash(el.anchor.originalXml)),
        text,
        mediaFrames,
      })
      receipts.push({
        layoutId: variant.layout.id,
        fixedElements: variant.layout.fixedElements,
        textFrames: text.length,
        fittedFrames,
      })
    } catch (error) {
      throw new Error(
        'Slide ' + (index + 1) + ': ' + (error instanceof Error ? error.message : String(error)),
      )
    }
  }
  for (let i = opened.deck.slides.length - 1; i >= 0; i--) {
    if (originalSlides.has(opened.deck.slides[i]!.path) && !deleteSlide(opened, i))
      throw new Error('Could not remove a source sample slide from the generated copy.')
  }
  signal?.throwIfAborted()
  const bytes = await savePptx(opened)
  const result = await openPptx(bytes)
  if (
    result.deck.size.cx !== template.size.cx ||
    result.deck.size.cy !== template.size.cy ||
    result.deck.slides.length !== pages.length
  )
    throw new Error('The generated deck size or slide count did not verify.')
  for (const [layout, before] of layouts) {
    const actual = partHashes(result.archive, layout)
    if ([...before].some(([path, value]) => actual.get(path) !== value))
      throw new Error('The saved template layout or its master/theme did not verify.')
  }
  for (const [index, slide] of result.deck.slides.entries()) {
    const expected = proof[index]!
    const chain = result.archive.resolveSlideChain(slide.path)
    const fixed = new Set(slide.elements.map((el) => hash(el.anchor.originalXml)))
    if (
      slide.path !== expected.path ||
      chain.layoutPath !== expected.layout ||
      !chain.masterPath ||
      [...expected.fixedParts].some(([path, value]) => {
        const part = result.archive.readBytes(path)
        return !part || hash(part) !== value
      }) ||
      expected.fixed.some((value) => !fixed.has(value))
    )
      throw new Error(
        'Slide ' + (index + 1) + ' did not preserve its template layout, master or fixed elements.',
      )
    const texts = slide.elements.map(textOf)
    if (expected.text.some((value) => !texts.includes(value)))
      throw new Error('Slide ' + (index + 1) + ' did not retain its filled text slots.')
    const generated = slide.elements.filter(
      (el) => !expected.fixed.includes(hash(el.anchor.originalXml)),
    )
    for (const { type, box } of expected.mediaFrames) {
      const found = generated.some((el) => {
        if (el.type !== type) return false
        const actual = frameOf(el)
        return (
          Math.abs(actual.x - box.x) < 1 &&
          Math.abs(actual.y - box.y) < 1 &&
          Math.abs(actual.w - box.w) < 1 &&
          Math.abs(actual.h - box.h) < 1
        )
      })
      if (!found) throw new Error('Slide ' + (index + 1) + ' did not retain its ' + type + ' slot.')
    }
    if (overflow({ ...slide, elements: generated }, result, deps))
      throw new Error('Slide ' + (index + 1) + ' has overflowing text after it was saved.')
  }
  return {
    bytes,
    verification: {
      templateId: template.id,
      size: template.size,
      sha256: hash(bytes),
      pages: receipts,
    },
    warnings,
  }
}

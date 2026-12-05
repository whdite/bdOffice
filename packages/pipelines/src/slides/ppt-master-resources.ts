/** Local, versioned PPT Master assets. Only selected data is returned to the
 * agent; neither upstream scripts nor SVG markup are executed. */
import manifest from './vendor/ppt-master/manifest.json'
import type { PageSpec, SpecElement, SpecChart, SpecTable } from './page-spec'

export const PPT_MASTER_MANIFEST = {
  format: manifest.format,
  repository: manifest.repository,
  commit: manifest.commit,
  license: manifest.license,
  counts: manifest.counts,
}
export function isPptMasterPageId(id: string) {
  return manifest.pageIds.includes(id)
}
export const SLIDE_RESOURCE_KINDS = [
  'brand',
  'style',
  'layout',
  'deck',
  'chart',
  'table',
  'icon',
] as const
export type SlideResourceKind = (typeof SLIDE_RESOURCE_KINDS)[number]
type ResourceMode = 'design' | 'collection' | 'page' | 'chart' | 'table' | 'image' | 'reference'
type Box = { x: number; y: number; w: number; h: number }
type TextStyle = {
  font: string
  sizePt: number
  color: string
  bold: boolean
  align: 'left' | 'center' | 'right'
}
type ChartStyle = { chartType: string; colors: string[]; legend: boolean; legendPosition: string }
type TableStyle = {
  columnWidths?: number[]
  headerFill?: string
  headerText?: string
  bodyText?: string
  font?: string
  fontSize?: number
}
export interface SlideResourceSlot {
  id: string
  sourceId: string
  kind: 'text' | 'image' | 'chart' | 'table'
  placeholder: string
  box: Box
  style: TextStyle
  required: boolean
  chartStyle?: ChartStyle
  tableStyle?: TableStyle
}
type Blueprint = {
  canvas: { width: number; height: number }
  master?: string
  layout?: string
  name: string
  fixed: SpecElement[]
  slots: SlideResourceSlot[]
  warnings: string[]
  fit: 'native-16:9' | 'contain-on-16:9'
}
type Resource = {
  id: string
  kind: SlideResourceKind
  name: string
  description: string
  keywords: string[]
  path: string
  mode: ResourceMode
  collection?: string
  pages?: string[]
  assets?: string[]
  design?: string
  blueprint?: Blueprint
  svg?: string
  style?: ChartStyle | TableStyle
  box?: Box
  attribution?: string
}
type Asset = { id: string; kind: 'asset'; name: string; path: string; ext: string; bytes: string }
type CorePack = { entries: Record<string, Resource>; assets: Record<string, Asset> }

async function unpack<T>(encoded: string): Promise<T> {
  const bytes = Uint8Array.from(atob(encoded), (c) => c.charCodeAt(0))
  const stream = new Response(bytes).body!.pipeThrough(new DecompressionStream('gzip'))
  return JSON.parse(await new Response(stream).text()) as T
}
let corePromise: Promise<CorePack> | undefined
let iconPromise: Promise<Record<string, Resource>> | undefined
function core() {
  return (corePromise ??= import('./vendor/ppt-master/core.json').then((m) =>
    unpack<CorePack>(m.default.gzipBase64),
  ))
}
function icons() {
  return (iconPromise ??= import('./vendor/ppt-master/icons.json').then((m) =>
    unpack<Record<string, Resource>>(m.default.gzipBase64),
  ))
}
function own<T>(table: Record<string, T>, id: string): T | undefined {
  return Object.prototype.hasOwnProperty.call(table, id) ? table[id] : undefined
}
async function findResource(id: unknown): Promise<Resource | undefined> {
  if (typeof id !== 'string' || !id.startsWith('pm:') || id.length > 260) return
  return id.startsWith('pm:icon/') ? own(await icons(), id) : own((await core()).entries, id)
}

const ALIASES: Record<string, string> = {
  汇报: 'report operating review presentation core',
  财务: 'financial metric table column',
  经营: 'operating review',
  方案: 'proposal consulting decision',
  科研: 'academic research',
  论文: 'academic research',
  教学: 'workshop teaching',
  培训: 'workshop teaching duty manual',
  产品: 'product launch',
  发布: 'product launch keynote',
  营销: 'creative pitch',
  封面: 'title slide cover',
  目录: 'agenda toc',
  章节: 'section header',
  对比: 'comparison two content',
  四比三: 'presentation core 43',
  竖版: 'story vertical',
  方形: 'moments square',
  小红书: 'xiaohongshu post',
  双栏: 'two content comparison',
  图片: 'picture caption image',
  数据: 'data chart insight',
  图表: 'chart insight',
  指标: 'kpi dashboard metric',
  流程: 'process timeline',
  时间轴: 'timeline process',
  表格: 'table summary record',
  柱状图: 'column chart',
  条形图: 'horizontal bar chart',
  折线图: 'line chart',
  饼图: 'pie chart',
  环形图: 'donut chart',
  散点图: 'scatter chart',
  漏斗: 'funnel',
  甘特图: 'gantt chart',
  矩阵: 'matrix',
  图标: 'icon',
  箭头: 'arrow',
  向右: 'right',
  搜索: 'search',
  用户: 'user',
  文件: 'file',
  设置: 'settings',
  日历: 'calendar',
  消息: 'message',
}
function normalize(s: string) {
  return s.normalize('NFKC').toLowerCase().replace(/[_/-]/g, ' ').replace(/\s+/g, ' ').trim()
}
function termsFor(query: string) {
  const q = normalize(query)
  return [
    ...new Set([
      ...q.split(/[\s,，、;；]+/).filter(Boolean),
      ...Object.entries(ALIASES)
        .filter(([k]) => q.includes(k))
        .flatMap(([, v]) => v.split(' ')),
    ]),
  ]
}
const CHART_KINDS: Record<string, { kind: SpecChart['kind']; barDir?: 'bar' | 'col' }> = {
  area_chart: { kind: 'area' },
  column_chart: { kind: 'bar', barDir: 'col' },
  grouped_bar_chart: { kind: 'bar', barDir: 'col' },
  horizontal_bar_chart: { kind: 'bar', barDir: 'bar' },
  stacked_bar_chart: { kind: 'barStacked', barDir: 'col' },
  line_chart: { kind: 'line' },
  pie_chart: { kind: 'pie' },
  donut_chart: { kind: 'doughnut' },
  scatter_chart: { kind: 'scatter' },
  radar_chart: { kind: 'radar' },
}
function chartKind(resource: Resource) {
  return CHART_KINDS[resource.id.split('/').at(-1)!]
}
function useMode(resource: Resource) {
  if (resource.kind === 'chart') return chartKind(resource) ? 'native-chart' : 'reference'
  if (resource.kind === 'table') return 'native-table'
  if (resource.mode === 'page') return 'native-page'
  return resource.mode
}
function resultRow(r: Resource) {
  return {
    id: r.id,
    kind: r.kind,
    name: r.name,
    description: r.description,
    mode: useMode(r),
    ...(r.collection ? { collection: r.collection } : {}),
    ...(r.blueprint ? { canvas: r.blueprint.canvas, fit: r.blueprint.fit } : {}),
    ...(r.pages ? { pageCount: r.pages.length } : {}),
  }
}
export async function searchSlideResources(query = '', kind?: string, limit = 8) {
  const q = normalize(query)
  const terms = termsFor(q)
  const explicitCanvas =
    /4\s*[:：]\s*3|四比三|竖版|竖屏|方形|小红书|square|portrait|vertical|story|43\b/i.test(query)
  const table = kind === 'icon' ? await icons() : (await core()).entries
  const candidates = Object.values(table).filter((r) => !kind || r.kind === kind)
  return candidates
    .map((r, index) => {
      const title = normalize(`${r.name} ${r.id} ${r.keywords.join(' ')}`)
      const description = normalize(r.description)
      const matchScore =
        (q && title.includes(q) ? 20 : 0) +
        terms.reduce(
          (sum, term) => sum + (title.includes(term) ? 5 : description.includes(term) ? 1 : 0),
          0,
        )
      const wide = !explicitCanvas && r.blueprint?.fit === 'native-16:9' ? 8 : 0
      return { r, index, score: matchScore + wide, matches: !q || matchScore > 0 }
    })
    .filter(({ matches }) => matches)
    .sort((a, b) => b.score - a.score || a.index - b.index)
    .slice(0, Math.max(1, Math.min(20, Math.floor(limit) || 8)))
    .map(({ r }) => resultRow(r))
}

export function pptMasterAssetUrl(id: string) {
  return `ppt-master://asset/${encodeURIComponent(id)}`
}
export function isPptMasterAssetUrl(value: string) {
  return value.startsWith('ppt-master://asset/') && value.length <= 900
}
export async function loadPptMasterImage(
  value: string,
): Promise<{ bytes: Uint8Array; ext: string; attribution?: string } | null> {
  if (!isPptMasterAssetUrl(value)) return null
  let id: string
  try {
    id = decodeURIComponent(value.slice('ppt-master://asset/'.length))
  } catch {
    return null
  }
  if (id.startsWith('pm:icon/')) {
    const icon = await findResource(id)
    return icon?.mode === 'image' && icon.svg
      ? { bytes: new TextEncoder().encode(icon.svg), ext: 'svg', attribution: icon.attribution }
      : null
  }
  const asset = own((await core()).assets, id)
  return asset
    ? { bytes: Uint8Array.from(atob(asset.bytes), (c) => c.charCodeAt(0)), ext: asset.ext }
    : null
}

export async function getSlideResource(id: unknown, includeSource = false) {
  const resource = await findResource(id)
  if (!resource) {
    const asset = typeof id === 'string' ? own((await core()).assets, id) : undefined
    return asset
      ? {
          id: asset.id,
          kind: 'asset',
          name: asset.name,
          path: asset.path,
          imageUrl: pptMasterAssetUrl(asset.id),
          source: PPT_MASTER_MANIFEST.repository,
          commit: manifest.commit,
        }
      : undefined
  }
  const pack = resource.pages || resource.assets ? await core() : undefined
  const pages = resource.pages?.flatMap((key) => {
    const page = pack && own(pack.entries, key)
    return page ? [resultRow(page)] : []
  })
  const assets = resource.assets?.flatMap((key) => {
    const asset = pack && own(pack.assets, key)
    return asset ? [{ id: asset.id, name: asset.name, imageUrl: pptMasterAssetUrl(asset.id) }] : []
  })
  const blueprints = [
    ...(resource.blueprint ? [resource.blueprint] : []),
    ...(resource.pages ?? []).flatMap((key) => {
      const page = pack && own(pack.entries, key)
      return page?.blueprint ? [page.blueprint] : []
    }),
  ]
  const palette = [
    ...new Set(
      blueprints
        .flatMap((bp) => [
          ...bp.slots.flatMap((slot) => [
            slot.style.color,
            slotColor(bp, slot),
            ...(slot.chartStyle?.colors ?? []),
            slot.tableStyle?.headerFill,
            slot.tableStyle?.headerText,
            slot.tableStyle?.bodyText,
          ]),
          ...bp.fixed.flatMap((el) =>
            el.type === 'shape'
              ? [el.fill, el.stroke?.color]
              : el.type === 'text'
                ? el.paragraphs.flatMap((p) => p.runs.map((r) => r.color))
                : [],
          ),
        ])
        .filter((c): c is string => !!c),
    ),
  ]
  return {
    ...resultRow(resource),
    source: PPT_MASTER_MANIFEST.repository,
    commit: manifest.commit,
    sourcePath: `skills/ppt-master/templates/${resource.path}`,
    ...(resource.design ? { designGuide: resource.design } : {}),
    ...(pages ? { pages } : {}),
    ...(assets ? { assets } : {}),
    ...(palette.length ? { palette } : {}),
    ...(resource.blueprint
      ? {
          slots: resource.blueprint.slots,
          master: resource.blueprint.master,
          layout: resource.blueprint.layout,
          warnings: resource.blueprint.warnings,
          dataNote:
            'Fill the actual source slots; the SVG prototype contains illustrative placeholders and sample values, not facts.',
        }
      : {}),
    ...(resource.style
      ? {
          style: resource.style,
          ...(resource.kind === 'chart' ? { nativeChart: chartKind(resource) ?? null } : {}),
          dataNote:
            'Supply real data. Source SVG values are illustrative and are never inserted automatically.',
        }
      : {}),
    ...(resource.mode === 'image' ? { imageUrl: pptMasterAssetUrl(resource.id) } : {}),
    ...(resource.attribution ? { attribution: resource.attribution } : {}),
    ...(includeSource && resource.svg
      ? { sourceSvg: resource.svg.slice(0, 80_000), sourceTruncated: resource.svg.length > 80_000 }
      : {}),
  }
}

/** Compact planning context: the full SVGs and icon pack never enter the prompt. */
export async function slideResourcePlanningContext(ids: readonly string[]) {
  const pack = await core()
  const selected = ids.map((id) => own(pack.entries, id))
  if (selected.some((r) => !r))
    return {
      ok: false as const,
      error: 'Unknown design resource ID. Search the resource catalogue first.',
    }
  const pages: Resource[] = []
  const guides: string[] = []
  const designGuides: string[] = []
  for (const r of selected) {
    if (!r) continue
    if (r.design) {
      guides.push(`${r.id}: ${r.design.slice(0, 6000)}`)
      if (r.kind === 'brand' || r.kind === 'style' || r.kind === 'deck')
        designGuides.push(`${r.id}: ${r.design.slice(0, 4000)}`)
    }
    if (r.blueprint) pages.push(r)
    for (const id of r.pages ?? []) {
      const page = own(pack.entries, id)
      if (page?.blueprint) pages.push(page)
    }
  }
  const unique = [...new Map(pages.map((r) => [r.id, r])).values()]
  const guide = [
    ...guides,
    'Available concrete PPT Master page IDs (use exact resource_id when suitable):',
    ...unique.map(
      (r) =>
        `${r.id} — ${r.name}; slots: ${r.blueprint!.slots.map((s) => `${s.id}:${s.kind}${s.required ? '*' : ''}`).join(', ')}`,
    ),
  ].join('\n')
  return {
    ok: true as const,
    guide: guide.slice(0, 20_000),
    designGuide: designGuides.join('\n').slice(0, 7000),
    pages: unique.map((r) => resultRow(r)),
  }
}

export async function chooseLayoutResourcePage(
  ids: readonly string[],
  layout: string,
  pageType: string,
) {
  if (!ids.length) return undefined
  const pack = await core()
  const candidates = ids.flatMap((id) => {
    const r = own(pack.entries, id)
    return r?.blueprint
      ? [r]
      : (r?.pages ?? []).flatMap((p) => {
          const pg = own(pack.entries, p)
          return pg?.blueprint ? [pg] : []
        })
  })
  if (!candidates.length) return undefined
  const roles: Record<string, string[]> = {
    cover: ['title_slide', 'cover'],
    agenda: ['toc', 'agenda', 'title_content'],
    section: ['section_header'],
    explain: ['title_content', 'editorial_split'],
    compare: ['comparison', 'two_content'],
    steps: ['process_timeline'],
    timeline: ['process_timeline'],
    kpi: ['kpi_dashboard'],
    photo: ['picture_caption'],
    quote: ['hero_statement'],
    summary: ['hero_statement', 'title_content'],
    closing: ['closing', 'thank', 'hero_statement'],
    'case-study': ['editorial_split', 'two_content'],
    practice: ['title_content'],
  }
  const role = layout.toLowerCase()
  const keys =
    roles[role] ??
    (role.includes('comparison')
      ? roles.compare
      : role.includes('timeline')
        ? roles.timeline
        : role.includes('kpi')
          ? roles.kpi
          : pageType === 'cover'
            ? roles.cover
            : pageType === 'closing'
              ? roles.closing
              : undefined)
  if (!keys) return undefined
  for (const key of keys) {
    const r = candidates.find((p) => p.path.toLowerCase().includes(key))
    if (r) return r.id
  }
  return undefined
}

type ResolveResult =
  | { ok: true; spec: PageSpec; resourceId: string; warnings: string[] }
  | { ok: false; error: string }
const asRecord = (value: unknown): Record<string, unknown> =>
  value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : {}
function textValue(value: unknown): string {
  if (typeof value === 'string') return value.trim()
  if (typeof value === 'number' && Number.isFinite(value)) return String(value)
  if (Array.isArray(value) && value.every((item) => typeof item === 'string'))
    return value.join('\n').trim()
  return ''
}
function luminance(hex: string) {
  const rgb = [1, 3, 5]
    .map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
    .map((v) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4))
  return 0.2126 * rgb[0]! + 0.7152 * rgb[1]! + 0.0722 * rgb[2]!
}
function contrast(a: string, b: string) {
  const x = luminance(a),
    y = luminance(b)
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)
}
function slotColor(bp: Blueprint, slot: SlideResourceSlot) {
  const x = slot.box.x + slot.box.w / 2,
    y = slot.box.y + slot.box.h / 2
  const under = [...bp.fixed]
    .reverse()
    .find(
      (el) =>
        (el.type === 'image' || (el.type === 'shape' && el.fill)) &&
        x >= el.x &&
        x <= el.x + el.w &&
        y >= el.y &&
        y <= el.y + el.h,
    )
  if (under?.type === 'image') return slot.style.color
  const bg = under?.type === 'shape' && under.fill ? under.fill : '#FFFFFF'
  if (contrast(slot.style.color, bg) >= 4.5) return slot.style.color
  // Neutral prototype placeholders often use light gray outline text. On
  // real slide content preserve the hierarchy but choose readable ink.
  return contrast('#334155', bg) > contrast('#F8FAFC', bg) ? '#334155' : '#F8FAFC'
}
function textInSlot(slot: SlideResourceSlot, text: string, color: string): SpecElement | undefined {
  if (!text) return
  const { box, style } = slot
  let sizePt = Math.min(60, style.sizePt)
  const min = Math.min(sizePt, 12)
  // Conservative CJK and Latin width estimate. Never silently clip a supplied slot.
  const lines = (size: number) =>
    text.split('\n').reduce((sum, line) => {
      const advance = [...line].reduce(
        (w, c) => w + ((c.codePointAt(0) ?? 0) > 127 ? 1.06 : /[MW@%]/.test(c) ? 0.95 : 0.62),
        0,
      )
      return sum + Math.max(1, Math.ceil((advance * size * 4) / 3 / Math.max(1, box.w - 6)))
    }, 0)
  while (sizePt > min && lines(sizePt) * sizePt * 1.68 > box.h) sizePt = Math.max(min, sizePt - 1)
  if (lines(sizePt) * sizePt * 1.68 > box.h + 2) return
  return {
    type: 'text',
    ...box,
    valign: 'top',
    paragraphs: text.split('\n').map((line) => ({
      align: style.align,
      runs: [{ text: line, sizePt, font: style.font, color, bold: style.bold }],
    })),
  }
}
function chartFromData(
  box: Box,
  data: unknown,
  kind: { kind: SpecChart['kind']; barDir?: 'bar' | 'col' },
  style?: ChartStyle,
): SpecChart | undefined {
  const d = asRecord(data)
  if (
    !Array.isArray(d.categories) ||
    !d.categories.length ||
    d.categories.length > 100 ||
    !d.categories.every((v) => typeof v === 'string')
  )
    return
  if (
    !Array.isArray(d.series) ||
    !d.series.length ||
    d.series.length > 12 ||
    !d.series.every((value) => {
      const s = asRecord(value)
      return (
        typeof s.name === 'string' &&
        Array.isArray(s.values) &&
        s.values.length === (d.categories as string[]).length &&
        s.values.every((n) => typeof n === 'number' && Number.isFinite(n))
      )
    })
  )
    return
  const single = ['pie', 'doughnut'].includes(kind.kind)
  if (
    single &&
    (d.series.length !== 1 || (d.series as { values: number[] }[])[0]!.values.some((v) => v < 0))
  )
    return
  return {
    type: 'chart',
    ...box,
    ...kind,
    categories: d.categories as string[],
    series: d.series as SpecChart['series'],
    ...(typeof d.title === 'string' ? { title: d.title } : {}),
    ...(style?.colors.length ? { colorScheme: style.colors } : {}),
    legendPos: style?.legend === false ? 'none' : 'b',
  }
}
function tableFromData(box: Box, data: unknown, style?: TableStyle): SpecTable | undefined {
  const d = asRecord(data)
  if (
    !Array.isArray(d.cells) ||
    !d.cells.length ||
    d.cells.length > 30 ||
    !Array.isArray(d.cells[0])
  )
    return
  const cols = d.cells[0].length
  if (
    !cols ||
    cols > 16 ||
    !d.cells.every(
      (row) =>
        Array.isArray(row) &&
        row.length === cols &&
        row.every((v) => typeof v === 'string' || (typeof v === 'number' && Number.isFinite(v))),
    )
  )
    return
  return {
    type: 'table',
    ...box,
    cells: (d.cells as unknown[][]).map((row) => row.map(String)),
    header: d.header !== false,
    ...(style?.columnWidths?.length === cols ? { columnWidths: style.columnWidths } : {}),
    ...(style?.font ? { font: style.font } : {}),
    ...(style?.fontSize ? { sizePt: Math.min(24, Math.max(8, style.fontSize * 0.75)) } : {}),
    ...(style?.headerFill ? { headerFill: style.headerFill } : {}),
    ...(style?.headerText ? { headerColor: style.headerText } : {}),
    ...(style?.bodyText ? { bodyColor: style.bodyText } : {}),
  }
}
function validBox(value: unknown, fallback: Box): Box | undefined {
  if (value === undefined) return fallback
  const b = asRecord(value)
  if (![b.x, b.y, b.w, b.h].every((v) => typeof v === 'number' && Number.isFinite(v))) return
  const r = b as Box
  return r.x >= 0 && r.y >= 0 && r.w > 0 && r.h > 0 && r.x + r.w <= 1280 && r.y + r.h <= 720
    ? r
    : undefined
}

/** Instantiate the source layout with real slot values, or a native component
 * from a selected resource. The PNG/SVG samples are never used as page content. */
export async function resolveSlideResource(
  id: unknown,
  input: unknown,
  opts: { localImages?: boolean } = {},
): Promise<ResolveResult> {
  const resource = await findResource(id)
  if (!resource)
    return {
      ok: false,
      error: 'Unknown PPT Master resource ID. Search the local resource catalogue.',
    }
  const params = asRecord(input)
  const fail = (error: string): ResolveResult => ({ ok: false, error })
  const success = (elements: SpecElement[], warnings: string[] = []): ResolveResult => ({
    ok: true,
    spec: { elements },
    resourceId: resource.id,
    warnings,
  })
  const bp = resource.blueprint
  if (bp) {
    const supplied = asRecord(params.slots)
    const extra = Object.keys(supplied).filter((key) => !bp.slots.some((slot) => slot.id === key))
    if (extra.length)
      return fail(`Unknown slot(s): ${extra.join(', ')}. Read the resource contract first.`)
    const elements: SpecElement[] = structuredClone(bp.fixed)
    const missing: string[] = []
    for (const slot of bp.slots) {
      const value = Object.prototype.hasOwnProperty.call(supplied, slot.id)
        ? supplied[slot.id]
        : undefined
      if (value === undefined || value === null || value === '') {
        if (slot.required) missing.push(slot.id)
        continue
      }
      let element: SpecElement | undefined
      if (slot.kind === 'text') element = textInSlot(slot, textValue(value), slotColor(bp, slot))
      else if (slot.kind === 'image' && typeof value === 'string' && value.trim()) {
        const source = value.trim()
        if (isPptMasterAssetUrl(source)) {
          if (await loadPptMasterImage(source))
            element = { type: 'image', ...slot.box, url: source }
        } else if (/^https?:\/\//i.test(source) || opts.localImages)
          element = { type: 'image', ...slot.box, url: source }
      } else if (slot.kind === 'chart') {
        const d = asRecord(value)
        const selected = await findResource(d.resourceId)
        const k =
          d.resourceId !== undefined
            ? selected?.kind === 'chart'
              ? chartKind(selected)
              : undefined
            : { kind: slot.chartStyle?.chartType === 'line' ? ('line' as const) : ('bar' as const) }
        if (k)
          element = chartFromData(
            slot.box,
            d,
            k,
            (selected?.style as ChartStyle) ?? slot.chartStyle,
          )
      } else if (slot.kind === 'table') element = tableFromData(slot.box, value, slot.tableStyle)
      if (!element)
        return fail(
          `Slot ${slot.id} (${slot.kind}) does not fit or lacks valid content. Supply the real values for this slot.`,
        )
      elements.push(element)
    }
    if (missing.length) return fail(`Missing required slots: ${missing.join(', ')}.`)
    return success(elements, [
      ...bp.warnings,
      ...(bp.fit === 'contain-on-16:9'
        ? ['The source canvas is fitted proportionally on the current 16:9 PPTX canvas.']
        : []),
    ])
  }
  const box = validBox(params.box, resource.box ?? { x: 80, y: 150, w: 1120, h: 480 })
  if (!box) return fail('Component box must be inside the 1280x720 canvas.')
  if (resource.kind === 'chart') {
    const k = chartKind(resource)
    if (!k)
      return fail(
        'This chart is available as a design reference; its exact data geometry is not supported by the native chart engine yet.',
      )
    const el = chartFromData(box, params.data, k, resource.style as ChartStyle)
    return el
      ? success([el])
      : fail('Supply categories and equally sized finite series from the actual source data.')
  }
  if (resource.kind === 'table') {
    const el = tableFromData(box, params.data, resource.style as TableStyle)
    return el ? success([el]) : fail('Supply a rectangular data.cells grid of real values.')
  }
  if (resource.mode === 'image')
    return success(
      [{ type: 'image', ...box, url: pptMasterAssetUrl(resource.id) }],
      resource.attribution ? [resource.attribution] : [],
    )
  return fail(
    'Select one concrete layout page or component. Design and collection resources provide guidance and page IDs.',
  )
}

export const SLIDE_RESOURCE_SEARCH_FIELDS = {
  query: {
    type: 'string',
    description:
      'Topic, scenario, layout role, visualization or icon keyword (Chinese or English).',
  },
  kind: {
    type: 'string',
    enum: SLIDE_RESOURCE_KINDS,
    description: 'Resource category. Use icon explicitly to search the icon library.',
  },
  limit: { type: 'integer', minimum: 1, maximum: 20 },
}
export const SLIDE_RESOURCE_GET_FIELDS = {
  id: { type: 'string', description: 'Exact pm: resource ID returned by search.' },
  includeSource: {
    type: 'boolean',
    description: 'Include original SVG reference only when needed, not as page content.',
  },
}
export const SLIDE_RESOURCE_RESOLVE_FIELDS = {
  id: SLIDE_RESOURCE_GET_FIELDS.id,
  slots: {
    type: 'object',
    description:
      'Values by exact slot ID for a concrete page. Images are URLs, charts use categories and series, tables use cells.',
  },
  data: { type: 'object', description: 'Real data for a chart or table resource.' },
  box: { type: 'object', description: 'Optional component placement x,y,w,h in 1280x720 px.' },
}

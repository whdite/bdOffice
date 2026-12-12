/** Local, versioned PPT Master assets. Only selected data is returned to the
 * agent; neither upstream scripts nor SVG markup are executed. */
import manifest from './vendor/ppt-master/manifest.json'
import exampleManifest from './vendor/ppt-master/examples-manifest.json'
import type { PageSpec, SpecElement, SpecChart, SpecTable } from './page-spec'
import { resolveFontForText } from './visual-theme'

/** Structured design tokens are applied after the user picks a visual layer.
 * They carry no content, factual examples or external artwork. */
export interface SlideVisualTheme {
  background: string
  surface: string
  foreground: string
  accent: string
  secondary: string
  palette: string[]
  titleFont: string
  bodyFont: string
}
export interface PptMasterExampleTemplate {
  id: string
  name: string
  exampleTitle: string
  category: string
  kind: 'example'
  pageCount: number
  canvas: { width: number; height: number }
  fit: 'native-16:9' | 'contain-on-16:9'
  pages: Array<{
    id: string
    name: string
    role: string
    previewAvailable: boolean
    canvas: { width: number; height: number }
    fit: 'native-16:9' | 'contain-on-16:9'
  }>
  coverPageId: string
  theme: SlideVisualTheme
  sourcePath: string
}
const exampleIndex = exampleManifest as unknown as {
  format: number
  repository: string
  commit: string
  license: string
  counts: {
    projects: number
    pages: number
    slots: Record<string, number>
    pageRoles: Record<string, number>
  }
  pageIds: string[]
  projects: PptMasterExampleTemplate[]
  styleExamples: Record<string, string>
}
export const PPT_MASTER_EXAMPLES = {
  repository: exampleIndex.repository,
  commit: exampleIndex.commit,
  license: exampleIndex.license,
  counts: exampleIndex.counts,
}
export const PPT_MASTER_EXAMPLE_TEMPLATES = exampleIndex.projects
export const PPT_MASTER_STYLE_EXAMPLES = exampleIndex.styleExamples
const concretePageIds = new Set([...manifest.pageIds, ...exampleIndex.pageIds])

export const PPT_MASTER_MANIFEST = {
  format: manifest.format,
  repository: manifest.repository,
  commit: manifest.commit,
  license: manifest.license,
  counts: manifest.counts,
  examples: PPT_MASTER_EXAMPLES,
}
export function isPptMasterPageId(id: string) {
  return concretePageIds.has(id)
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
  bodyFill?: string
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
  role?: string
  theme?: SlideVisualTheme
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
let exampleCorePromise: Promise<CorePack> | undefined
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
function examples() {
  return (exampleCorePromise ??= import('./vendor/ppt-master/examples-core.json').then((m) =>
    unpack<CorePack>(m.default.gzipBase64),
  ))
}
function resourcePack(id: string) {
  return id.startsWith('pm:example/') ? examples() : core()
}
function own<T>(table: Record<string, T>, id: string): T | undefined {
  return Object.prototype.hasOwnProperty.call(table, id) ? table[id] : undefined
}
async function findResource(id: unknown): Promise<Resource | undefined> {
  if (typeof id !== 'string' || !id.startsWith('pm:') || id.length > 260) return
  return id.startsWith('pm:icon/')
    ? own(await icons(), id)
    : own((await resourcePack(id)).entries, id)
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
  算力: 'cpu chip server',
  芯片: 'cpu chip',
  计算: 'cpu calculator',
  智能: 'brain cpu sparkles',
  思考: 'brain lightbulb',
  推理: 'brain git branch',
  学习: 'book brain graduation',
  开源: 'code git github',
  代码: 'code terminal',
  算法: 'code cpu network',
  效率: 'zap bolt gauge',
  性能: 'gauge zap rocket',
  加速: 'rocket zap fast',
  架构: 'layers server network',
  系统: 'server layers cpu',
  网络: 'network globe share',
  模型: 'cpu layers box',
  参数: 'sliders settings',
  训练: 'activity cpu layers',
  安全: 'shield lock',
  合规: 'shield check',
  隐私: 'lock eye',
  增长: 'trending chart arrow',
  收益: 'trending coins chart',
  成本: 'coins dollar scale',
  趋势: 'trending line chart',
  创新: 'sparkles lightbulb rocket',
  突破: 'rocket zap star',
  前沿: 'sparkles compass rocket',
  未来: 'compass rocket sparkles',
  团队: 'users team',
  协作: 'users handshake share',
  客户: 'user heart',
  目标: 'target flag compass',
  战略: 'compass target chess',
  核心: 'target layers diamond',
  云: 'cloud server',
  存储: 'database hard drive',
  数据库: 'database server',
  平衡: 'scale balance',
  评估: 'check clipboard scale',
  周期: 'clock refresh calendar',
  里程碑: 'flag calendar milestone',
  结语: 'flag check compass',
  总结: 'check list flag',
  展望: 'compass rocket eye',
  精度: 'target sliders gauge',
  速度: 'gauge zap rocket',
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
function nativeSourceChartType(type?: string): { kind: SpecChart['kind']; barDir?: 'bar' | 'col' } {
  const value = (type ?? '').toLowerCase().replace(/[\s_-]/g, '')
  if (value.includes('line')) return { kind: 'line' }
  if (value.includes('donut') || value.includes('doughnut')) return { kind: 'doughnut' }
  if (value.includes('pie')) return { kind: 'pie' }
  if (value.includes('scatter')) return { kind: 'scatter' }
  if (value.includes('radar')) return { kind: 'radar' }
  if (value.includes('area')) return { kind: 'area' }
  if (value.includes('stack'))
    return { kind: 'barStacked', barDir: value.includes('bar') ? 'bar' : 'col' }
  return { kind: 'bar', barDir: value.includes('bar') && !value.includes('column') ? 'bar' : 'col' }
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
    ...(r.role ? { role: r.role } : {}),
  }
}

/** Product UI catalogue. The base template is selected in Slides, not by an
 * Agent tool. Collections retain their concrete source pages and provenance. */
export interface VisualSlideTemplate {
  id: string
  name: string
  description: string
  kind: 'layout' | 'deck'
  pageCount: number
  canvas: { width: number; height: number }
  fit: Blueprint['fit']
  pages: Array<{ id: string; name: string; previewAvailable: boolean }>
}

export async function listVisualSlideTemplates(): Promise<VisualSlideTemplate[]> {
  const pack = await core()
  return Object.values(pack.entries)
    .filter((r) => r.mode === 'collection' && (r.kind === 'layout' || r.kind === 'deck'))
    .flatMap((r) => {
      const pages = (r.pages ?? []).flatMap((id) => {
        const page = own(pack.entries, id)
        return page?.blueprint ? [page] : []
      })
      const first = pages[0]?.blueprint
      if (!first) return []
      return [
        {
          id: r.id,
          name: r.name,
          description: r.description,
          kind: r.kind as 'layout' | 'deck',
          pageCount: pages.length,
          canvas: first.canvas,
          fit: first.fit,
          pages: pages.map((p) => ({ id: p.id, name: p.name, previewAvailable: !!p.svg })),
        },
      ]
    })
    .sort((a, b) => {
      const order = [
        'presentation_core',
        'report_core',
        'editorial_bleed',
        'presentation_core_43',
        'moments_square',
        'story_vertical',
        'xiaohongshu_post',
      ]
      const rank = (id: string) => {
        const index = order.indexOf(id.split('/').at(-1)!)
        return index < 0 ? order.length : index
      }
      return rank(a.id) - rank(b.id) || a.name.localeCompare(b.name)
    })
}

/** Exact local SVG source preview. No model call, remote image load or HTML
 * insertion. Resolve relative image references only against the pinned pack;
 * previews remain inert SVG image resources, never inline DOM markup. */
export async function loadVisualSlidePreview(id: string): Promise<string | undefined> {
  const pack = await core()
  const r = own(pack.entries, id)
  if (!r?.blueprint || !r.svg) return
  const svg = r.svg
  if (
    /<!DOCTYPE|<!ENTITY|<\?xml-stylesheet|<(?:[\w-]+:)?(?:script|foreignObject|iframe|object|embed|audio|video|animate|set)\b|\son[\w:-]+\s*=|@import/i.test(
      svg,
    ) ||
    !/<svg\b/i.test(svg)
  )
    return
  // CSS paint servers may reference local fragments only.
  if (
    [...svg.matchAll(/url\(\s*(['"]?)(.*?)\1\s*\)/gi)].some(
      (m) => !/^#[\w:.-]+$/.test(m[2]?.trim() ?? ''),
    )
  )
    return
  const byPath = new Map(Object.values(pack.assets).map((a) => [a.path, a]))
  const resolved = svg.replace(
    /\b((?:xlink:)?href)\s*=\s*(['"])(.*?)\2/gi,
    (_all, key: string, quote: string, raw: string) => {
      const value = raw.trim()
      if (
        /^#[\w:.-]+$/.test(value) ||
        /^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/=\r\n]+$/i.test(value)
      )
        return `${key}=${quote}${value}${quote}`
      // The bundled deck reference paths are relative to the source SVG.
      if (/^(?:[a-z][a-z\d+.-]*:|\/\/|[/\\])|[?#]/i.test(value)) return ''
      const parts = r.path.split('/').slice(0, -1)
      for (const part of value.split('/')) {
        if (!part || part === '.') continue
        if (part === '..') {
          if (parts.length < 2) return ''
          parts.pop()
        } else parts.push(part)
      }
      const asset = byPath.get(parts.join('/'))
      if (!asset || !['png', 'jpg', 'jpeg', 'gif', 'webp'].includes(asset.ext)) return ''
      const mime = asset.ext === 'jpg' ? 'jpeg' : asset.ext
      return `${key}=${quote}data:image/${mime};base64,${asset.bytes}${quote}`
    },
  )
  return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(resolved)
}
export async function searchSlideResources(query = '', kind?: string, limit = 8) {
  const q = normalize(query)
  const terms = termsFor(q)
  const explicitCanvas =
    /4\s*[:：]\s*3|四比三|竖版|竖屏|方形|小红书|square|portrait|vertical|story|43\b/i.test(query)
  const table = kind === 'icon' ? await icons() : (await core()).entries
  const candidates = [
    ...Object.values(table),
    ...(!kind || kind === 'deck' ? Object.values((await examples()).entries) : []),
  ].filter((r) => !kind || r.kind === kind)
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
  const asset = own((await core()).assets, id) ?? own((await examples()).assets, id)
  return asset
    ? { bytes: Uint8Array.from(atob(asset.bytes), (c) => c.charCodeAt(0)), ext: asset.ext }
    : null
}

export async function getSlideResource(id: unknown, includeSource = false) {
  const resource = await findResource(id)
  if (!resource) {
    const asset =
      typeof id === 'string'
        ? (own((await core()).assets, id) ?? own((await examples()).assets, id))
        : undefined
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
  const pack = resource.pages || resource.assets ? await resourcePack(resource.id) : undefined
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
            slot.tableStyle?.bodyFill,
          ]),
          ...bp.fixed.flatMap((el) =>
            el.type === 'shape'
              ? [
                  ...(typeof el.fill === 'string'
                    ? [el.fill]
                    : el.fill
                      ? el.fill.stops.map((s) => s.color)
                      : []),
                  el.stroke?.color,
                ]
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
    source: resource.id.startsWith('pm:example/')
      ? PPT_MASTER_EXAMPLES.repository
      : PPT_MASTER_MANIFEST.repository,
    commit: resource.id.startsWith('pm:example/') ? exampleIndex.commit : manifest.commit,
    sourcePath: resource.id.startsWith('pm:example/')
      ? resource.path
      : `skills/ppt-master/templates/${resource.path}`,
    ...(resource.design ? { designGuide: resource.design } : {}),
    ...(pages ? { pages } : {}),
    ...(assets ? { assets } : {}),
    ...(palette.length ? { palette } : {}),
    ...(resource.theme ? { theme: resource.theme } : {}),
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

export interface SuggestedSlideIcon {
  id: string
  name: string
  url: string
}

/**
 * Offline semantic lookup over the bundled vector icon pack (12k+ SVG icons).
 * Prefers clean UI icon sets (tabler/phosphor/chunk) and deduplicates icon
 * basenames so a single slide receives diverse vector anchors.
 */
export async function suggestSlideIcons(
  query: string,
  limit = 4,
): Promise<SuggestedSlideIcon[]> {
  const max = Math.max(1, Math.min(8, Math.floor(limit) || 4))
  const terms = termsFor(query).filter((t) => t.length >= 2)
  if (!terms.length) return []
  const pack = await icons()
  const ranked: Array<{ r: Resource; score: number; baseName: string }> = []
  for (const r of Object.values(pack)) {
    if (r.mode !== 'image' || !r.svg) continue
    const baseName = r.id.split('/').at(-1) ?? r.name
    const isBrandPack = r.id.includes('/simple-icons/')
    const hay = normalize(`${r.name} ${baseName} ${r.keywords.join(' ')}`)
    let hits = 0
    let score = 0
    for (const term of terms) {
      if (baseName === term) {
        score += 12
        hits++
      } else if (hay.includes(term)) {
        score += 5
        hits++
      }
    }
    if (hits === 0) continue
    if (!isBrandPack) score += 3
    ranked.push({ r, score, baseName })
  }
  ranked.sort((a, b) => b.score - a.score || a.r.id.localeCompare(b.r.id))
  const seenNames = new Set<string>()
  const out: SuggestedSlideIcon[] = []
  for (const item of ranked) {
    const key = item.baseName.replace(/-(outline|filled|solid|fill|bold|duotone)$/, '')
    if (seenNames.has(key)) continue
    seenNames.add(key)
    out.push({ id: item.r.id, name: item.r.name, url: pptMasterAssetUrl(item.r.id) })
    if (out.length >= max) break
  }
  return out
}

function clipSectionAtLine(text: string, maxChars: number): string {
  if (text.length <= maxChars) return text.trim()
  const slice = text.slice(0, maxChars)
  const nl = slice.lastIndexOf('\n')
  return (nl > maxChars * 0.6 ? slice.slice(0, nl) : slice).trim()
}

/**
 * Compact a markdown style specification without blindly truncating away the
 * trailing Visual System Defaults, Color Scheme, Typography, and Image/Icon
 * sections (which sit past char 5,500 in all 14 visual style guides).
 */
export function compactDesignSpec(
  design: string,
  budget: number,
  mode: 'style' | 'planning' = 'style',
): string {
  const clean = design.trim()
  if (clean.length <= budget) return clean
  const matches = [...clean.matchAll(/^##\s+.+$/gm)]
  if (matches.length < 2) return clipSectionAtLine(clean, budget)

  const intro = clean.slice(0, matches[0]!.index).trim()
  const sections = matches.map((m, i) => {
    const start = m.index!
    const end = i + 1 < matches.length ? matches[i + 1]!.index! : clean.length
    return { index: i, heading: m[0], body: clean.slice(start, end).trim() }
  })

  const priorityOf = (heading: string): number => {
    const h = heading.toLowerCase()
    if (/\bi\.\b|overview/.test(h)) return 1
    if (mode === 'style') {
      if (/visual|color|palette|typography|system defaults/.test(h)) return 2
      if (/image|icon|asset|photo/.test(h)) return 3
      if (/evidence|data|chart|table/.test(h)) return 4
      if (/page role|layout|vocabulary/.test(h)) return 5
      return 6
    }
    if (/page role|layout|vocabulary/.test(h)) return 2
    if (/visual|color|palette|typography|system defaults/.test(h)) return 3
    if (/evidence|data|chart|table/.test(h)) return 4
    if (/image|icon|asset|photo/.test(h)) return 5
    return 6
  }

  const ordered = [...sections].sort(
    (a, b) => priorityOf(a.heading) - priorityOf(b.heading) || a.index - b.index,
  )
  const kept = new Map<number, string>()
  let remaining = budget
  const introChunk = intro ? clipSectionAtLine(intro, Math.min(320, Math.floor(budget * 0.1))) : ''
  if (introChunk) remaining -= introChunk.length + 2

  for (const sec of ordered) {
    if (remaining < 180) break
    const prio = priorityOf(sec.heading)
    const cap = prio === 1 ? Math.min(remaining, 900) : remaining
    const piece = clipSectionAtLine(sec.body, cap)
    if (piece.length > sec.heading.length + 12) {
      kept.set(sec.index, piece)
      remaining -= piece.length + 2
    }
  }

  const parts = [
    ...(introChunk ? [introChunk] : []),
    ...sections.filter((s) => kept.has(s.index)).map((s) => kept.get(s.index)!),
  ]
  return parts.join('\n\n').slice(0, budget)
}

/** Compact planning context: the full SVGs and icon pack never enter the prompt. */
export async function slideResourcePlanningContext(ids: readonly string[]) {
  const selected = await Promise.all(ids.map(findResource))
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
      guides.push(`${r.id}: ${compactDesignSpec(r.design, 7500, 'planning')}`)
      if (r.kind === 'brand' || r.kind === 'style' || r.kind === 'deck' || r.mode === 'collection')
        designGuides.push(`${r.id}: ${compactDesignSpec(r.design, 6200, 'style')}`)
    }
    if (r.mode === 'collection' && (r.kind === 'layout' || r.kind === 'deck')) {
      const detail = await getSlideResource(r.id)
      if (detail && 'palette' in detail && detail.palette?.length)
        designGuides.push(`${r.id} source palette: ${detail.palette.slice(0, 18).join(', ')}`)
    }
    if (r.blueprint) pages.push(r)
    for (const id of r.pages ?? []) {
      const page = await findResource(id)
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
    guide: guide.slice(0, 22_000),
    designGuide: designGuides.join('\n').slice(0, 9500),
    pages: unique.map((r) => resultRow(r)),
  }
}

export async function chooseLayoutResourcePage(
  ids: readonly string[],
  layout: string,
  pageType: string,
  pageIndex = 1,
) {
  if (!ids.length) return undefined
  const candidates: Resource[] = []
  for (const id of ids) {
    const r = await findResource(id)
    if (r?.blueprint) candidates.push(r)
    else
      for (const pageId of r?.pages ?? []) {
        const page = await findResource(pageId)
        if (page?.blueprint) candidates.push(page)
      }
  }
  if (!candidates.length) return undefined
  // Callers can first restrict ids to the user-selected base, then broaden
  // to supplementary collections only where that base cannot fit the role.
  const roles: Record<string, string[]> = {
    cover: ['title_slide', 'cover'],
    agenda: ['toc', 'agenda', 'title_content'],
    section: ['section_header', 'section_divider', 'chapter'],
    explain: ['title_content', 'editorial_split', 'split', 'content'],
    content: ['title_content', 'editorial_split', 'split', 'content'],
    compare: ['comparison', 'two_content'],
    steps: ['process_timeline', 'process', 'three_row', 'timeline'],
    timeline: ['process_timeline', 'timeline', 'process'],
    kpi: ['kpi_dashboard'],
    chart: ['chart', 'data'],
    table: ['table', 'data'],
    data: ['chart', 'data', 'kpi_dashboard', 'table'],
    photo: ['picture_caption'],
    quote: ['hero_statement'],
    summary: ['hero_statement', 'title_content'],
    closing: ['closing', 'thank', 'hero_statement'],
    'case-study': ['editorial_split', 'two_content'],
    practice: ['title_content'],
  }
  const role = layout.toLowerCase()
  const componentKind = /chart|图表|柱状|折线/i.test(role)
    ? 'chart'
    : /table|表格/i.test(role)
      ? 'table'
      : undefined
  const compatible = componentKind
    ? candidates.filter((p) => p.blueprint!.slots.some((s) => s.kind === componentKind))
    : candidates
  if (!compatible.length) return undefined
  const examplePages = compatible.filter((p) => p.id.startsWith('pm:example/'))
  if (examplePages.length && examplePages.length === compatible.length) {
    const requested =
      componentKind ??
      (/cover|封面/i.test(role) || pageType === 'cover'
        ? 'cover'
        : /closing|summary|总结|结尾/i.test(role) || pageType === 'closing'
          ? 'closing'
          : /agenda|toc|目录/i.test(role)
            ? 'agenda'
            : /section|chapter|章节/i.test(role)
              ? 'section'
              : /photo|image|图片/i.test(role)
                ? 'photo'
                : undefined)
    if (requested) {
      const exact = examplePages.filter((p) => p.role === requested)
      if (exact.length) return exact[(Math.max(1, pageIndex) - 1) % exact.length]?.id
      if (componentKind) return examplePages[(Math.max(1, pageIndex) - 1) % examplePages.length]?.id
    }
    const bodies = examplePages.filter(
      (p) => !['cover', 'closing', 'section', 'agenda'].includes(p.role ?? ''),
    )
    const semanticPath = /timeline|steps|process|流程|时间轴/i.test(role)
      ? /timeline|process|steps|flow|roadmap/i
      : /compare|comparison|对比/i.test(role)
        ? /compar|versus|options|alternatives/i
        : undefined
    const named = semanticPath ? bodies.filter((p) => semanticPath.test(p.path)) : []
    if (named.length) return named[(Math.max(1, pageIndex) - 1) % named.length]?.id
    const preferred = /compare|comparison|对比/i.test(role)
      ? bodies.filter(
          (p) =>
            p.blueprint!.slots.filter((s) => s.kind === 'text' && s.placeholder === 'body')
              .length >= 2,
        )
      : bodies.filter((p) => p.role === 'content')
    const pool = preferred.length ? preferred : bodies.length ? bodies : examplePages
    return pool[(Math.max(1, pageIndex) - 1) % pool.length]?.id
  }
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
              : pageType === 'data'
                ? roles.data
                : roles.content)
  if (!keys) return undefined
  for (const key of keys) {
    const r = compatible.find((p) => p.path.toLowerCase().includes(key))
    if (r) return r.id
  }
  if (componentKind) return compatible[0]?.id
  // Localized or custom semantic roles can still reuse a compatible text
  // page; never fall back to a cover/closing frame for arbitrary body content.
  if (pageType === 'content' || pageType === 'data') {
    return candidates.find(
      (p) =>
        p.blueprint!.slots.some((s) => s.kind === 'text') &&
        !p.blueprint!.slots.some((s) => s.required && s.kind === 'image') &&
        !/(?:cover|title_slide|closing|thank|ending|section|chapter)/i.test(p.path),
    )?.id
  }
  return candidates[0]?.id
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
  const rawBg = under?.type === 'shape' ? under.fill : undefined
  const bg =
    typeof rawBg === 'string' ? rawBg : (rawBg?.stops[0]?.color ?? '#FFFFFF')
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
      runs: [
        {
          text: line,
          sizePt,
          font: resolveFontForText(style.font, line) ?? style.font,
          color,
          bold: style.bold,
        },
      ],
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
  const readableInk = (ink: string, bg: string) =>
    contrast(ink, bg) >= 4.5
      ? ink
      : contrast('#0F172A', bg) >= contrast('#FFFFFF', bg)
        ? '#0F172A'
        : '#FFFFFF'
  const cells = (d.cells as unknown[][]).map((row) => row.map(String))
  const tableFont = resolveFontForText(style?.font, cells.flat().join(''))
  return {
    type: 'table',
    ...box,
    cells,
    header: d.header !== false,
    ...(style?.columnWidths?.length === cols ? { columnWidths: style.columnWidths } : {}),
    ...(tableFont ? { font: tableFont } : {}),
    ...(style?.fontSize ? { sizePt: Math.min(24, Math.max(8, style.fontSize * 0.75)) } : {}),
    ...(style?.headerFill ? { headerFill: style.headerFill } : {}),
    ...(style?.headerText || style?.headerFill
      ? { headerColor: readableInk(style.headerText ?? '#334155', style.headerFill ?? '#F1F5F9') }
      : {}),
    ...(style?.bodyText || style?.bodyFill
      ? { bodyColor: readableInk(style.bodyText ?? '#0F172A', style.bodyFill ?? '#FFFFFF') }
      : {}),
    ...(style?.bodyFill ? { bodyFill: style.bodyFill } : {}),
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
            : nativeSourceChartType(slot.chartStyle?.chartType)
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

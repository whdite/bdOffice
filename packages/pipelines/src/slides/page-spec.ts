/**
 * Local single-page generation: a structured JSON slide spec (written by an
 * LLM through the app's own AI transport) is built directly into a one-slide
 * PPTX with pptx-engine primitives — no HTML intermediate, no conversion step.
 *
 * The spec's element model mirrors what an editable deck needs (and what
 * Genspark's gen_pptx capture emits): absolutely positioned shapes, images
 * (center-cropped to their frame) and text runs on a fixed px canvas.
 *
 * Host facilities (network fetch, image decoding, font metrics) are injected so
 * this module stays testable in plain Node and usable from the genoffice CLI.
 */
import {
  addChart,
  addElement,
  addPicture,
  addTable,
  createBlankPptx,
  editPictureSrcRect,
  editTableCellText,
  editTableStyle,
  openPptx,
  promoteSlideBackground,
  savePptx,
  setElementEffects,
  setElementFill,
  setPictureOpacity,
  setShapeCustomGeometry,
  setSlideBackground,
  validCustGeomPath,
  type CustGeomPath,
  type CustGeomPathCmd,
  type EffectsPatch,
  type Paragraph,
  type TextElement,
  type TextRun,
  type NewChartKind,
  type OpenedPptx,
  type TableBorderPreset,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, EMU_PER_PX_96, type FontMetricsProvider } from '@genoffice/pptx-render'
import { coverCropFractions } from './cover-crop'
import { expandLayoutContainers } from './layout-compiler'
import { parseLenientJson } from './lenient-json'
import { isPptMasterAssetUrl, loadPptMasterImage } from './ppt-master-resources'
import { resolveFontForText } from './visual-theme'

export const SPEC_CANVAS_W = 1280
export const SPEC_CANVAS_H = 720

const MAX_ELEMENTS = 48
const MAX_IMAGES = 8
const MAX_TEXT_LEN = 4000

// Inline generated images use the same MIME set as the application downloader.
const INLINE_IMAGE_URL_RE = /^data:image\/(?:png|jpeg|gif|webp);base64,[a-z0-9+/=\s]+$/i

export function isSupportedImageSourceUrl(value: string): boolean {
  return (
    /^https?:\/\//i.test(value) || INLINE_IMAGE_URL_RE.test(value) || isPptMasterAssetUrl(value)
  )
}

/** Preset geometries the spec may use; unknown kinds fall back to rect instead of emitting invalid prst XML. */
const SHAPE_KINDS = new Set([
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'chevron',
  'diamond',
  'parallelogram',
  'trapezoid',
  'hexagon',
  'pentagon',
  'pie',
  'donut',
  'star5',
  'heart',
  'cloud',
  'line',
  'lineArrow',
])

const IMAGE_SHAPE_KINDS = new Set(
  [...SHAPE_KINDS].filter((k) => k !== 'line' && k !== 'lineArrow'),
)

const TABLE_BORDER_PRESETS = new Set<TableBorderPreset>([
  'all',
  'none',
  'horizontal',
  'headerBottom',
  'outer',
])

export interface SpecRun {
  text: string
  lang?: string
  sizePt?: number
  bold?: boolean
  italic?: boolean
  color?: string
  font?: string
}

export interface SpecParagraph {
  runs: SpecRun[]
  align?: 'left' | 'center' | 'right' | 'justify'
  lineSpacingPct?: number
  spaceBeforePt?: number
  spaceAfterPt?: number
  bullet?: boolean
}

export interface SpecGradientFill {
  type: 'linear' | 'radial'
  /** Degrees for linear gradients (0-360, e.g. 135 for top-left to bottom-right). */
  angle?: number
  stops: Array<{ pos: number; color: string }>
}

export interface SpecShadow {
  color?: string
  blurPt?: number
  distPt?: number
  angleDeg?: number
  inner?: boolean
}

export interface SpecGlow {
  color: string
  radiusPt?: number
}

export interface SpecInsets {
  l?: number
  t?: number
  r?: number
  b?: number
}

interface SpecBase {
  x: number
  y: number
  w: number
  h: number
  /** Optional clockwise rotation in degrees (-360..360). */
  rotation?: number
}

export interface SpecShape extends SpecBase {
  type: 'shape'
  shape: string
  fill?: string | SpecGradientFill
  stroke?: { color: string; widthPt: number }
  paragraphs?: SpecParagraph[]
  valign?: 'top' | 'middle' | 'bottom'
  /** Optional text padding inside the shape in px (default 0 for exact legacy coordinates). */
  insets?: SpecInsets
  shadow?: SpecShadow
  glow?: SpecGlow
  /** mirror the shape horizontally (an arrow points the other way) */
  flipH?: boolean
  /** mirror vertically; a `line` box draws bottom-left to top-right */
  flipV?: boolean
  /** DrawingML preset shape adjustments, such as a rounded panel's radius. */
  adjustments?: Record<string, number>
  /** Optional SVG path `d` string in local shape px coordinates (`0..w`, `0..h`),
   * serialized as native DrawingML `<a:custGeom>` via `setShapeCustomGeometry`. */
  customPath?: string
}

export interface SpecText extends SpecBase {
  type: 'text'
  paragraphs: SpecParagraph[]
  valign?: 'top' | 'middle' | 'bottom'
  /** Optional inner text padding in px (default 0). */
  insets?: SpecInsets
  shadow?: SpecShadow
  glow?: SpecGlow
}

export interface SpecImage extends SpecBase {
  type: 'image'
  url: string
  /** Optional clipping shape preset (e.g. 'roundRect', 'ellipse', 'hexagon'). */
  shape?: string
  /** Optional DrawingML preset adjustments (e.g. { adj: 12000 } for roundRect corners). */
  adjustments?: Record<string, number>
  /** Optional image opacity (0.05..1). */
  opacity?: number
  shadow?: SpecShadow
  glow?: SpecGlow
}

export interface SpecChart extends SpecBase {
  type: 'chart'
  kind: NewChartKind
  barDir?: 'bar' | 'col'
  title?: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  colorScheme?: string[]
  pointColors?: Array<Array<string | undefined> | undefined>
  legendPos?: 'b' | 't' | 'r' | 'l' | 'none'
  dataLabels?: boolean
  gridlines?: boolean
  catAxisTitle?: string
  valAxisTitle?: string
  gapWidthPct?: number
  holeSizePct?: number
}

export interface SpecTable extends SpecBase {
  type: 'table'
  cells: string[][]
  header?: boolean
  columnWidths?: number[]
  font?: string
  sizePt?: number
  headerFill?: string
  headerColor?: string
  bodyColor?: string
  bodyFill?: string
  borderColor?: string
  borderWidthPt?: number
  borderPreset?: TableBorderPreset
}

export type SpecElement = SpecShape | SpecText | SpecImage | SpecChart | SpecTable
const CHART_KINDS = new Set<NewChartKind>([
  'bar',
  'barStacked',
  'barPercentStacked',
  'line',
  'area',
  'pie',
  'doughnut',
  'scatter',
  'radar',
  'comboBarLine',
  'pie3D',
  'bar3D',
])

export interface PageSpec {
  background?: string | SpecGradientFill
  elements: SpecElement[]
}

const EMU_PER_PT = 12700

function textLanguage(value: unknown): string | undefined {
  return typeof value === 'string' && /^[a-z]{2,3}(?:-[a-z0-9]{2,8}){0,3}$/i.test(value)
    ? value
    : undefined
}

// Generated text does not inherit a meaningful locale from a blank deck. The
// native renderer and PowerPoint use language tags for East Asian line breaks.
function inferTextLanguage(text: string): string | undefined {
  if (/[\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text)) return 'ja-JP'
  if (/\p{Script=Hangul}/u.test(text)) return 'ko-KR'
  if (/\p{Script=Han}/u.test(text)) return 'zh-CN'
  return undefined
}

function asRecord(v: unknown): Record<string, unknown> {
  return v && typeof v === 'object' ? (v as Record<string, unknown>) : {}
}

/** #RGB / #RRGGBB / #RRGGBBAA → normalized #RRGGBB(AA), else undefined */
function normColor(v: unknown): string | undefined {
  if (typeof v !== 'string') return undefined
  let hex = v.trim().replace(/^#/, '').toUpperCase()
  if (/^[0-9A-F]{3}$/.test(hex)) hex = [...hex].map((c) => c + c).join('')
  return /^[0-9A-F]{6}([0-9A-F]{2})?$/.test(hex) ? `#${hex}` : undefined
}

/** Table shading/border writers expect 6-digit #RRGGBB without alpha. */
function normColor6(v: unknown): string | undefined {
  const c = normColor(v)
  return c ? c.slice(0, 7) : undefined
}

function num(v: unknown): number | undefined {
  const n = typeof v === 'string' ? Number(v) : v
  return typeof n === 'number' && Number.isFinite(n) ? n : undefined
}

function parseGradientFill(v: unknown): SpecGradientFill | undefined {
  if (!v || typeof v !== 'object' || Array.isArray(v)) return undefined
  const rec = asRecord(v)
  const rawStops = Array.isArray(rec.stops) ? rec.stops : []
  const stops: Array<{ pos: number; color: string }> = []
  for (const s of rawStops.slice(0, 6)) {
    const sr = asRecord(s)
    const color = normColor(sr.color)
    const pos = num(sr.pos)
    if (color && pos !== undefined) {
      stops.push({ pos: Math.max(0, Math.min(1, pos)), color })
    }
  }
  if (stops.length < 2) return undefined
  stops.sort((a, b) => a.pos - b.pos)
  const type = rec.type === 'radial' || rec.radial === true ? 'radial' : 'linear'
  const angle = num(rec.angle)
  return {
    type,
    ...(type === 'linear' && angle !== undefined ? { angle: ((angle % 360) + 360) % 360 } : {}),
    stops,
  }
}

function parseFillValue(v: unknown): string | SpecGradientFill | undefined {
  return normColor(v) ?? parseGradientFill(v)
}

function parseShadow(v: unknown): SpecShadow | undefined {
  if (!v || typeof v !== 'object' || Array.isArray(v)) return undefined
  const rec = asRecord(v)
  const color = normColor(rec.color)
  const blurPt = num(rec.blurPt)
  const distPt = num(rec.distPt)
  const angleDeg = num(rec.angleDeg)
  if (!color && blurPt === undefined && distPt === undefined && angleDeg === undefined)
    return undefined
  return {
    ...(color ? { color } : {}),
    ...(blurPt !== undefined ? { blurPt: Math.max(0, Math.min(48, blurPt)) } : {}),
    ...(distPt !== undefined ? { distPt: Math.max(0, Math.min(48, distPt)) } : {}),
    ...(angleDeg !== undefined ? { angleDeg: ((angleDeg % 360) + 360) % 360 } : {}),
    ...(rec.inner === true ? { inner: true } : {}),
  }
}

function parseGlow(v: unknown): SpecGlow | undefined {
  if (!v || typeof v !== 'object' || Array.isArray(v)) return undefined
  const rec = asRecord(v)
  const color = normColor(rec.color)
  if (!color) return undefined
  const radiusPt = num(rec.radiusPt)
  return {
    color,
    ...(radiusPt !== undefined ? { radiusPt: Math.max(1, Math.min(48, radiusPt)) } : {}),
  }
}

function parseInsets(v: unknown): SpecInsets | undefined {
  if (!v || typeof v !== 'object' || Array.isArray(v)) return undefined
  const rec = asRecord(v)
  const clamp = (n: number | undefined) =>
    n !== undefined ? Math.max(0, Math.min(64, n)) : undefined
  const l = clamp(num(rec.l))
  const t = clamp(num(rec.t))
  const r = clamp(num(rec.r))
  const b = clamp(num(rec.b))
  if (l === undefined && t === undefined && r === undefined && b === undefined) return undefined
  return {
    ...(l !== undefined ? { l } : {}),
    ...(t !== undefined ? { t } : {}),
    ...(r !== undefined ? { r } : {}),
    ...(b !== undefined ? { b } : {}),
  }
}

function parseRotation(v: unknown): number | undefined {
  const n = num(v)
  if (n === undefined || n === 0) return undefined
  const norm = ((n % 360) + 360) % 360
  return norm === 0 ? undefined : norm
}

const MAX_CUSTOM_PATH_CHARS = 16000
const MAX_CUSTOM_PATH_CMDS = 512

/** Convert one SVG elliptical arc segment (endpoint parameterization) into 1-4 cubic Beziers. */
function arcToCubicSegments(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  phiDeg: number,
  largeArcFlag: number,
  sweepFlag: number,
  x2: number,
  y2: number,
): Array<[number, number, number, number, number, number]> {
  if (Math.hypot(x2 - x1, y2 - y1) < 1e-6) return []
  let rx = Math.abs(rxIn)
  let ry = Math.abs(ryIn)
  if (rx < 1e-6 || ry < 1e-6) return [[x1, y1, x2, y2, x2, y2]]
  const phi = (phiDeg * Math.PI) / 180
  const cosPhi = Math.cos(phi)
  const sinPhi = Math.sin(phi)
  const dx2 = (x1 - x2) / 2
  const dy2 = (y1 - y2) / 2
  const x1p = cosPhi * dx2 + sinPhi * dy2
  const y1p = -sinPhi * dx2 + cosPhi * dy2
  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
  if (lambda > 1) {
    const s = Math.sqrt(lambda)
    rx *= s
    ry *= s
  }
  const rx2 = rx * rx
  const ry2 = ry * ry
  const x1p2 = x1p * x1p
  const y1p2 = y1p * y1p
  const num = Math.max(0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2)
  const den = rx2 * y1p2 + ry2 * x1p2
  const coef = (largeArcFlag === sweepFlag ? -1 : 1) * (den > 1e-12 ? Math.sqrt(num / den) : 0)
  const cxp = (coef * rx * y1p) / ry
  const cyp = (-coef * ry * x1p) / rx
  const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2
  const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2

  const vecAngle = (ux: number, uy: number, vx: number, vy: number): number => {
    const dot = ux * vx + uy * vy
    const len = Math.hypot(ux, uy) * Math.hypot(vx, vy)
    const ratio = len > 1e-12 ? Math.max(-1, Math.min(1, dot / len)) : 1
    const sign = ux * vy - uy * vx < 0 ? -1 : 1
    return sign * Math.acos(ratio)
  }
  const ux = (x1p - cxp) / rx
  const uy = (y1p - cyp) / ry
  const vx = (-x1p - cxp) / rx
  const vy = (-y1p - cyp) / ry
  const theta1 = vecAngle(1, 0, ux, uy)
  let deltaTheta = vecAngle(ux, uy, vx, vy)
  if (!sweepFlag && deltaTheta > 0) deltaTheta -= 2 * Math.PI
  else if (sweepFlag && deltaTheta < 0) deltaTheta += 2 * Math.PI

  const segs = Math.max(1, Math.min(8, Math.ceil(Math.abs(deltaTheta) / (Math.PI / 2))))
  const dTheta = deltaTheta / segs
  const alpha = (4 / 3) * Math.tan(dTheta / 4)
  const out: Array<[number, number, number, number, number, number]> = []
  let t1 = theta1
  const toWorld = (px: number, py: number): [number, number] => [
    cosPhi * rx * px - sinPhi * ry * py + cx,
    sinPhi * rx * px + cosPhi * ry * py + cy,
  ]
  for (let i = 0; i < segs; i++) {
    const t2 = t1 + dTheta
    const cos1 = Math.cos(t1)
    const sin1 = Math.sin(t1)
    const cos2 = Math.cos(t2)
    const sin2 = Math.sin(t2)
    const [cp1x, cp1y] = toWorld(cos1 - alpha * sin1, sin1 + alpha * cos1)
    const [cp2x, cp2y] = toWorld(cos2 + alpha * sin2, sin2 - alpha * cos2)
    const [ex, ey] = i === segs - 1 ? [x2, y2] : toWorld(cos2, sin2)
    out.push([cp1x, cp1y, cp2x, cp2y, ex, ey])
    t1 = t2
  }
  return out
}

/**
 * Parse an SVG path `d` string in local shape px coordinates (`0..boxW`, `0..boxH`)
 * into a native DrawingML `CustGeomPath` scaled into `[0..targetW] x [0..targetH]`.
 */
export function svgPathToCustGeom(
  d: string,
  boxW: number,
  boxH: number,
  targetW: number,
  targetH: number,
): CustGeomPath | null {
  if (
    typeof d !== 'string' ||
    !d.trim() ||
    d.length > MAX_CUSTOM_PATH_CHARS ||
    !(boxW > 0) ||
    !(boxH > 0) ||
    !(targetW > 0) ||
    !(targetH > 0)
  ) {
    return null
  }
  const src = d.trim()
  const sx = targetW / boxW
  const sy = targetH / boxH
  let pos = 0
  const len = src.length
  const skipSep = () => {
    while (pos < len && /[\s,]/.test(src[pos]!)) pos++
  }
  const readNum = (): number | null => {
    skipSep()
    const m = /^[+-]?(?:\d*\.\d+|\d+\.?)(?:[eE][+-]?\d+)?/.exec(src.slice(pos))
    if (!m) return null
    pos += m[0].length
    const v = Number(m[0])
    return Number.isFinite(v) ? v : null
  }
  const readFlag = (): number | null => {
    skipSep()
    if (pos >= len) return null
    const ch = src[pos]
    if (ch !== '0' && ch !== '1') return null
    pos++
    return ch === '1' ? 1 : 0
  }

  const cmds: CustGeomPathCmd[] = []
  let cmd = ''
  let prevCmd = ''
  let cx = 0
  let cy = 0
  let startX = 0
  let startY = 0
  let lastCpx = 0
  let lastCpy = 0
  let lastQpx = 0
  let lastQpy = 0
  const push = (c: CustGeomPathCmd): boolean => {
    if (cmds.length >= MAX_CUSTOM_PATH_CMDS) return false
    cmds.push(c)
    return true
  }
  const pt = (x: number, y: number): [number, number] => [Math.round(x * sx), Math.round(y * sy)]

  while (pos < len) {
    skipSep()
    if (pos >= len) break
    const ch = src[pos]!
    if (/[MmLlHhVvCcSsQqTtAaZz]/.test(ch)) {
      cmd = ch
      pos++
      if (cmd === 'Z' || cmd === 'z') {
        if (!push({ op: 'Z', pts: [] })) return null
        cx = startX
        cy = startY
        prevCmd = cmd
        cmd = ''
        continue
      }
    } else if (!cmd) {
      return null
    }

    const rel = cmd === cmd.toLowerCase()
    const up = cmd.toUpperCase()
    if (up === 'M' || up === 'L') {
      const x = readNum()
      const y = readNum()
      if (x === null || y === null) return null
      cx = rel ? cx + x : x
      cy = rel ? cy + y : y
      if (up === 'M') {
        startX = cx
        startY = cy
        if (!push({ op: 'M', pts: pt(cx, cy) })) return null
        cmd = rel ? 'l' : 'L'
      } else {
        if (!push({ op: 'L', pts: pt(cx, cy) })) return null
      }
      prevCmd = up
    } else if (up === 'H') {
      const x = readNum()
      if (x === null) return null
      cx = rel ? cx + x : x
      if (!push({ op: 'L', pts: pt(cx, cy) })) return null
      prevCmd = up
    } else if (up === 'V') {
      const y = readNum()
      if (y === null) return null
      cy = rel ? cy + y : y
      if (!push({ op: 'L', pts: pt(cx, cy) })) return null
      prevCmd = up
    } else if (up === 'C') {
      const x1 = readNum()
      const y1 = readNum()
      const x2 = readNum()
      const y2 = readNum()
      const x = readNum()
      const y = readNum()
      if (x1 === null || y1 === null || x2 === null || y2 === null || x === null || y === null)
        return null
      const ax1 = rel ? cx + x1 : x1
      const ay1 = rel ? cy + y1 : y1
      const ax2 = rel ? cx + x2 : x2
      const ay2 = rel ? cy + y2 : y2
      const ax = rel ? cx + x : x
      const ay = rel ? cy + y : y
      if (!push({ op: 'C', pts: [...pt(ax1, ay1), ...pt(ax2, ay2), ...pt(ax, ay)] })) return null
      lastCpx = ax2
      lastCpy = ay2
      cx = ax
      cy = ay
      prevCmd = 'C'
    } else if (up === 'S') {
      const x2 = readNum()
      const y2 = readNum()
      const x = readNum()
      const y = readNum()
      if (x2 === null || y2 === null || x === null || y === null) return null
      const ax1 = prevCmd === 'C' || prevCmd === 'S' ? 2 * cx - lastCpx : cx
      const ay1 = prevCmd === 'C' || prevCmd === 'S' ? 2 * cy - lastCpy : cy
      const ax2 = rel ? cx + x2 : x2
      const ay2 = rel ? cy + y2 : y2
      const ax = rel ? cx + x : x
      const ay = rel ? cy + y : y
      if (!push({ op: 'C', pts: [...pt(ax1, ay1), ...pt(ax2, ay2), ...pt(ax, ay)] })) return null
      lastCpx = ax2
      lastCpy = ay2
      cx = ax
      cy = ay
      prevCmd = 'S'
    } else if (up === 'Q') {
      const x1 = readNum()
      const y1 = readNum()
      const x = readNum()
      const y = readNum()
      if (x1 === null || y1 === null || x === null || y === null) return null
      const ax1 = rel ? cx + x1 : x1
      const ay1 = rel ? cy + y1 : y1
      const ax = rel ? cx + x : x
      const ay = rel ? cy + y : y
      if (!push({ op: 'Q', pts: [...pt(ax1, ay1), ...pt(ax, ay)] })) return null
      lastQpx = ax1
      lastQpy = ay1
      cx = ax
      cy = ay
      prevCmd = 'Q'
    } else if (up === 'T') {
      const x = readNum()
      const y = readNum()
      if (x === null || y === null) return null
      const ax1 = prevCmd === 'Q' || prevCmd === 'T' ? 2 * cx - lastQpx : cx
      const ay1 = prevCmd === 'Q' || prevCmd === 'T' ? 2 * cy - lastQpy : cy
      const ax = rel ? cx + x : x
      const ay = rel ? cy + y : y
      if (!push({ op: 'Q', pts: [...pt(ax1, ay1), ...pt(ax, ay)] })) return null
      lastQpx = ax1
      lastQpy = ay1
      cx = ax
      cy = ay
      prevCmd = 'T'
    } else if (up === 'A') {
      const rx = readNum()
      const ry = readNum()
      const rot = readNum()
      const laf = readFlag()
      const sf = readFlag()
      const x = readNum()
      const y = readNum()
      if (
        rx === null ||
        ry === null ||
        rot === null ||
        laf === null ||
        sf === null ||
        x === null ||
        y === null
      )
        return null
      const ax = rel ? cx + x : x
      const ay = rel ? cy + y : y
      for (const [c1x, c1y, c2x, c2y, ex, ey] of arcToCubicSegments(
        cx,
        cy,
        rx,
        ry,
        rot,
        laf,
        sf,
        ax,
        ay,
      )) {
        if (!push({ op: 'C', pts: [...pt(c1x, c1y), ...pt(c2x, c2y), ...pt(ex, ey)] })) return null
      }
      cx = ax
      cy = ay
      prevCmd = 'A'
    } else {
      return null
    }
  }

  if (cmds.length < 2 || cmds[0]!.op !== 'M') return null
  const geom: CustGeomPath = {
    w: Math.max(1, Math.round(targetW)),
    h: Math.max(1, Math.round(targetH)),
    cmds,
  }
  return validCustGeomPath(geom) ? geom : null
}

/**
 * Index of the `}` that closes the object opening at `start`, tracking string
 * literals and escapes so a brace inside one does not count. -1 when the walk
 * runs out of text or the braces never balance.
 */
function matchingBrace(text: string, start: number): number {
  let depth = 0
  let inString = false
  let escaped = false
  for (let i = start; i < text.length; i++) {
    const c = text[i]
    if (inString) {
      if (escaped) escaped = false
      else if (c === '\\') escaped = true
      else if (c === '"') inString = false
      continue
    }
    if (c === '"') inString = true
    else if (c === '{') depth++
    else if (c === '}' && --depth === 0) return i
  }
  return -1
}

/**
 * Extracts and validates the spec from raw LLM output. Tolerant of fences and
 * junk around the JSON; invalid elements are dropped with a warning rather
 * than failing the page. Returns an error only when nothing usable remains,
 * phrased so it can be fed back to the model for a corrected attempt.
 */
export interface ParseSpecOptions {
  /** Accept local file paths and data: URLs as image sources (the CLI); default http(s) only. */
  localImages?: boolean
}

export function parsePageSpec(
  raw: string,
  canvasW = SPEC_CANVAS_W,
  canvasH = SPEC_CANVAS_H,
  opts: ParseSpecOptions = {},
): { ok: true; spec: PageSpec; warnings: string[] } | { ok: false; error: string } {
  const text = String(raw ?? '')
  const start = text.indexOf('{')
  if (start < 0) return { ok: false, error: 'no JSON object found in the output' }
  // Prose around the spec can carry braces of its own, so the object's own
  // closing brace is the one that matches it; the last brace in the text is
  // only a fallback for output the walk cannot balance.
  const matched = matchingBrace(text, start)
  const end = matched >= 0 ? matched : text.lastIndexOf('}')
  if (end <= start) return { ok: false, error: 'no JSON object found in the output' }
  let result = parseLenientJson(text.slice(start, end + 1))
  // A stray quote also misleads the brace walk; retry on the widest object before giving up.
  const last = text.lastIndexOf('}')
  if (!result.ok && last > end) {
    const wide = parseLenientJson(text.slice(start, last + 1))
    if (wide.ok) result = wide
  }
  if (!result.ok) return { ok: false, error: `invalid JSON: ${result.error}` }
  return parsePageSpecObject(result.value, canvasW, canvasH, opts)
}

/** Same validation as parsePageSpec for an already-parsed JSON value (one page of a deck spec). */
export function parsePageSpecObject(
  parsed: unknown,
  canvasW = SPEC_CANVAS_W,
  canvasH = SPEC_CANVAS_H,
  opts: ParseSpecOptions = {},
): { ok: true; spec: PageSpec; warnings: string[] } | { ok: false; error: string } {
  const root = asRecord(parsed)
  const rawElsInput = Array.isArray(root.elements) ? root.elements : []
  if (rawElsInput.length === 0)
    return { ok: false, error: 'the "elements" array is missing or empty' }

  const expanded = expandLayoutContainers(rawElsInput)
  const rawEls = expanded.elements
  const warnings: string[] = [...expanded.warnings]
  const elements: SpecElement[] = []
  /** Index each retained element had in the model's own array, so duplicate
      advice still names the element numbers the model wrote. */
  const keptRawIdx: number[] = []
  const keep = (el: SpecElement, rawIdx: number): void => {
    elements.push(el)
    keptRawIdx.push(rawIdx)
  }
  let images = 0

  const parseParagraphs = (v: unknown): SpecParagraph[] => {
    if (!Array.isArray(v)) return []
    const out: SpecParagraph[] = []
    for (const p of v) {
      const pr = asRecord(p)
      const runsRaw = Array.isArray(pr.runs) ? pr.runs : []
      const runs: SpecRun[] = []
      for (const r of runsRaw) {
        const rr = asRecord(r)
        const t = typeof rr.text === 'string' ? rr.text.slice(0, MAX_TEXT_LEN) : ''
        const sizePt = num(rr.sizePt)
        runs.push({
          text: t,
          ...(textLanguage(rr.lang) ? { lang: textLanguage(rr.lang) } : {}),
          ...(sizePt ? { sizePt: Math.min(Math.max(sizePt, 6), 160) } : {}),
          ...(rr.bold === true ? { bold: true } : {}),
          ...(rr.italic === true ? { italic: true } : {}),
          ...(normColor(rr.color) ? { color: normColor(rr.color) } : {}),
          ...(typeof rr.font === 'string' && rr.font.trim()
            ? { font: rr.font.trim().slice(0, 80) }
            : {}),
        })
      }
      if (runs.length === 0) runs.push({ text: '' })
      const align = pr.align
      const lineSpacingPct = num(pr.lineSpacingPct)
      const spaceBeforePt = num(pr.spaceBeforePt)
      const spaceAfterPt = num(pr.spaceAfterPt)
      out.push({
        runs,
        ...(align === 'left' || align === 'center' || align === 'right' || align === 'justify'
          ? { align }
          : {}),
        ...(lineSpacingPct ? { lineSpacingPct: Math.min(Math.max(lineSpacingPct, 60), 300) } : {}),
        ...(spaceBeforePt !== undefined
          ? { spaceBeforePt: Math.min(Math.max(spaceBeforePt, 0), 96) }
          : {}),
        ...(spaceAfterPt !== undefined
          ? { spaceAfterPt: Math.min(Math.max(spaceAfterPt, 0), 96) }
          : {}),
        ...(pr.bullet === true ? { bullet: true } : {}),
      })
    }
    return out
  }

  for (const [i, rawEl] of rawEls.entries()) {
    if (elements.length >= MAX_ELEMENTS) {
      warnings.push(`element cap ${MAX_ELEMENTS} reached; the rest were dropped`)
      break
    }
    const el = asRecord(rawEl)
    const x = num(el.x)
    const y = num(el.y)
    const w = num(el.w)
    const h = num(el.h)
    if (x === undefined || y === undefined || w === undefined || h === undefined) {
      warnings.push(`element ${i}: missing/non-numeric x/y/w/h, dropped`)
      continue
    }
    // Clamp into the canvas; drop elements whose origin already lies outside
    if (x >= canvasW || y >= canvasH || x + w <= 0 || y + h <= 0) {
      warnings.push(`element ${i}: outside the ${canvasW}x${canvasH} canvas, dropped`)
      continue
    }
    const cx = Math.max(0, Math.min(x, canvasW - 1))
    const cy = Math.max(0, Math.min(y, canvasH - 1))
    const cw = Math.max(0, Math.min(w - (cx - x), canvasW - cx))
    const ch = Math.max(0, Math.min(h - (cy - y), canvasH - cy))
    if (cw < 1 || ch < 1) {
      warnings.push(`element ${i}: outside the ${canvasW}x${canvasH} canvas, dropped`)
      continue
    }
    const rotation = parseRotation(el.rotation)
    const base = { x: cx, y: cy, w: cw, h: ch, ...(rotation !== undefined ? { rotation } : {}) }
    const type = el.type

    if (type === 'image') {
      const url =
        typeof el.url === 'string'
          ? el.url.trim().replace(/^https?:\/\//i, (scheme) => scheme.toLowerCase())
          : ''
      if (!/^https?:\/\//.test(url) && !isPptMasterAssetUrl(url) && !(opts.localImages && url)) {
        warnings.push(`element ${i}: image url must be http(s), dropped`)
        continue
      }
      if (images >= MAX_IMAGES) {
        warnings.push(`element ${i}: image cap ${MAX_IMAGES} reached, dropped`)
        continue
      }
      images += 1
      const opacity = num(el.opacity)
      const shadow = parseShadow(el.shadow)
      const glow = parseGlow(el.glow)
      const rawShape = typeof el.shape === 'string' ? el.shape.trim() : ''
      const shape = rawShape && IMAGE_SHAPE_KINDS.has(rawShape) ? rawShape : undefined
      const adjustments = Object.fromEntries(
        Object.entries(asRecord(el.adjustments)).filter(
          ([name, value]) =>
            /^adj\d*$/.test(name) &&
            typeof value === 'number' &&
            Number.isFinite(value) &&
            Math.abs(value) <= 1000000,
        ),
      ) as Record<string, number>
      keep(
        {
          type: 'image',
          url,
          ...base,
          ...(shape && shape !== 'rect' ? { shape } : {}),
          ...(shape && Object.keys(adjustments).length ? { adjustments } : {}),
          ...(opacity !== undefined ? { opacity: Math.max(0.05, Math.min(1, opacity)) } : {}),
          ...(shadow ? { shadow } : {}),
          ...(glow ? { glow } : {}),
        },
        i,
      )
      continue
    }

    if (type === 'chart') {
      const kind = el.kind as NewChartKind
      const categories = el.categories
      const series = el.series
      if (
        !CHART_KINDS.has(kind) ||
        !Array.isArray(categories) ||
        categories.length < 1 ||
        categories.length > 100 ||
        !categories.every((v) => typeof v === 'string') ||
        !Array.isArray(series) ||
        !series.length ||
        series.length > 12 ||
        !series.every((v) => {
          const s = asRecord(v)
          return (
            typeof s.name === 'string' &&
            Array.isArray(s.values) &&
            s.values.length === categories.length &&
            s.values.every((n) => typeof n === 'number' && Number.isFinite(n))
          )
        })
      )
        return {
          ok: false,
          error: `element ${i}: invalid native chart data; supply real categories and matching finite series`,
        }
      if (
        ['pie', 'doughnut', 'pie3D'].includes(kind) &&
        (series.length !== 1 || (series as SpecChart['series'])[0]!.values.some((v) => v < 0))
      )
        return { ok: false, error: `element ${i}: a pie chart needs one nonnegative series` }
      const colorScheme = Array.isArray(el.colorScheme)
        ? el.colorScheme
            .map(normColor6)
            .filter((c): c is string => !!c)
            .slice(0, 24)
        : []
      const pointColors = Array.isArray(el.pointColors)
        ? el.pointColors.slice(0, 12).map((row) =>
            Array.isArray(row) ? row.slice(0, 100).map((c) => normColor6(c)) : undefined,
          )
        : undefined
      const legendPos = el.legendPos
      const gapWidthPct = num(el.gapWidthPct)
      const holeSizePct = num(el.holeSizePct)
      keep(
        {
          type: 'chart',
          ...base,
          kind,
          categories: categories.map((v) => v.slice(0, 300)),
          series: (series as SpecChart['series']).map((s) => ({
            name: s.name.slice(0, 300),
            values: s.values,
          })),
          ...(el.barDir === 'bar' || el.barDir === 'col' ? { barDir: el.barDir } : {}),
          ...(typeof el.title === 'string' ? { title: el.title.slice(0, 500) } : {}),
          ...(colorScheme.length ? { colorScheme } : {}),
          ...(pointColors?.some((row) => row?.some(Boolean)) ? { pointColors } : {}),
          ...(legendPos === 'b' ||
          legendPos === 't' ||
          legendPos === 'r' ||
          legendPos === 'l' ||
          legendPos === 'none'
            ? { legendPos }
            : {}),
          ...(typeof el.dataLabels === 'boolean' ? { dataLabels: el.dataLabels } : {}),
          ...(typeof el.gridlines === 'boolean' ? { gridlines: el.gridlines } : {}),
          ...(typeof el.catAxisTitle === 'string' && el.catAxisTitle.trim()
            ? { catAxisTitle: el.catAxisTitle.trim().slice(0, 200) }
            : {}),
          ...(typeof el.valAxisTitle === 'string' && el.valAxisTitle.trim()
            ? { valAxisTitle: el.valAxisTitle.trim().slice(0, 200) }
            : {}),
          ...(gapWidthPct !== undefined
            ? { gapWidthPct: Math.max(0, Math.min(500, Math.round(gapWidthPct))) }
            : {}),
          ...(holeSizePct !== undefined
            ? { holeSizePct: Math.max(10, Math.min(90, Math.round(holeSizePct))) }
            : {}),
        },
        i,
      )
      continue
    }

    if (type === 'table') {
      const cells = el.cells
      if (
        !Array.isArray(cells) ||
        !cells.length ||
        cells.length > 30 ||
        !Array.isArray(cells[0]) ||
        !cells[0].length ||
        cells[0].length > 16 ||
        !cells.every(
          (row) =>
            Array.isArray(row) &&
            row.length === cells[0]!.length &&
            row.every(
              (v) => typeof v === 'string' || (typeof v === 'number' && Number.isFinite(v)),
            ),
        )
      )
        return { ok: false, error: `element ${i}: supply a rectangular grid of real table values` }
      const widths = el.columnWidths
      const sizePt = num(el.sizePt)
      const borderWidthPt = num(el.borderWidthPt)
      const borderPreset = el.borderPreset
      keep(
        {
          type: 'table',
          ...base,
          cells: (cells as unknown[][]).map((row) => row.map((v) => String(v).slice(0, 1000))),
          header: el.header !== false,
          ...(Array.isArray(widths) &&
          widths.length === cells[0].length &&
          widths.every((v) => typeof v === 'number' && Number.isFinite(v) && v > 0)
            ? { columnWidths: widths as number[] }
            : {}),
          ...(typeof el.font === 'string' ? { font: el.font.slice(0, 80) } : {}),
          ...(sizePt ? { sizePt: Math.min(24, Math.max(8, sizePt)) } : {}),
          ...(normColor6(el.headerFill) ? { headerFill: normColor6(el.headerFill) } : {}),
          ...(normColor6(el.headerColor) ? { headerColor: normColor6(el.headerColor) } : {}),
          ...(normColor6(el.bodyColor) ? { bodyColor: normColor6(el.bodyColor) } : {}),
          ...(normColor6(el.bodyFill) ? { bodyFill: normColor6(el.bodyFill) } : {}),
          ...(normColor6(el.borderColor) ? { borderColor: normColor6(el.borderColor) } : {}),
          ...(borderWidthPt !== undefined
            ? { borderWidthPt: Math.max(0.25, Math.min(8, borderWidthPt)) }
            : {}),
          ...(TABLE_BORDER_PRESETS.has(borderPreset as TableBorderPreset)
            ? { borderPreset: borderPreset as TableBorderPreset }
            : {}),
        },
        i,
      )
      continue
    }

    if (type === 'text') {
      const paragraphs = parseParagraphs(el.paragraphs)
      if (paragraphs.length === 0 || paragraphs.every((p) => !p.runs.some((r) => r.text.trim()))) {
        warnings.push(`element ${i}: text element without any text, dropped`)
        continue
      }
      const valign = el.valign
      const insets = parseInsets(el.insets)
      const shadow = parseShadow(el.shadow)
      const glow = parseGlow(el.glow)
      keep(
        {
          type: 'text',
          ...base,
          paragraphs,
          ...(valign === 'top' || valign === 'middle' || valign === 'bottom' ? { valign } : {}),
          ...(insets ? { insets } : {}),
          ...(shadow ? { shadow } : {}),
          ...(glow ? { glow } : {}),
        },
        i,
      )
      continue
    }

    if (type === 'shape') {
      const rawCustomPath = typeof el.customPath === 'string' ? el.customPath.trim() : ''
      const customPath =
        rawCustomPath &&
        svgPathToCustGeom(
          rawCustomPath,
          cw,
          ch,
          Math.max(1, Math.round(cw * 100)),
          Math.max(1, Math.round(ch * 100)),
        )
          ? rawCustomPath
          : undefined
      if (rawCustomPath && !customPath) {
        warnings.push(`element ${i}: invalid customPath ignored`)
      }
      let shape = typeof el.shape === 'string' ? el.shape.trim() : customPath ? 'custom' : 'rect'
      if (shape === 'custom') {
        if (!customPath) {
          warnings.push(`element ${i}: custom shape requires a valid customPath, using rect`)
          shape = 'rect'
        }
      } else if (!SHAPE_KINDS.has(shape)) {
        warnings.push(`element ${i}: unknown shape "${shape}", using rect`)
        shape = 'rect'
      }
      const fill = parseFillValue(el.fill)
      const strokeRec = asRecord(el.stroke)
      const strokeColor = normColor(strokeRec.color)
      const strokeWidth = num(strokeRec.widthPt)
      const stroke = strokeColor
        ? { color: strokeColor, widthPt: Math.min(Math.max(strokeWidth ?? 1, 0.25), 24) }
        : undefined
      const isLine = shape === 'line' || shape === 'lineArrow'
      if (!fill && !stroke && !isLine) {
        warnings.push(`element ${i}: shape without fill or stroke, dropped`)
        continue
      }
      const paragraphs = parseParagraphs(el.paragraphs)
      const valign = el.valign
      const insets = parseInsets(el.insets)
      const shadow = parseShadow(el.shadow)
      const glow = parseGlow(el.glow)
      const adjustments = Object.fromEntries(
        Object.entries(asRecord(el.adjustments)).filter(
          ([name, value]) =>
            /^adj\d*$/.test(name) &&
            typeof value === 'number' &&
            Number.isFinite(value) &&
            Math.abs(value) <= 1000000,
        ),
      ) as Record<string, number>
      keep(
        {
          type: 'shape',
          shape,
          ...base,
          ...(fill ? { fill } : {}),
          ...(stroke ? { stroke } : {}),
          ...(paragraphs.some((p) => p.runs.some((r) => r.text.trim())) ? { paragraphs } : {}),
          ...(valign === 'top' || valign === 'middle' || valign === 'bottom' ? { valign } : {}),
          ...(insets ? { insets } : {}),
          ...(shadow ? { shadow } : {}),
          ...(glow ? { glow } : {}),
          ...(el.flipH === true ? { flipH: true } : {}),
          ...(el.flipV === true ? { flipV: true } : {}),
          ...(Object.keys(adjustments).length ? { adjustments } : {}),
          ...(customPath ? { customPath } : {}),
        },
        i,
      )
      continue
    }

    warnings.push(`element ${i}: unknown type "${String(type)}", dropped`)
  }

  if (elements.length === 0) {
    return {
      ok: false,
      error: `no valid elements (${warnings.join('; ') || 'all dropped'})`,
    }
  }
  warnings.push(...duplicateTextWarnings(elements, keptRawIdx))
  const background = parseFillValue(root.background)
  return {
    ok: true,
    spec: {
      ...(background ? { background } : {}),
      elements,
    },
    warnings,
  }
}

/** Text of a spec element for the duplicate check, or null when it has none. */
function rawElementText(el: unknown): string | null {
  const rec = asRecord(el)
  if (rec.type !== 'text' && rec.type !== 'shape') return null
  if (!Array.isArray(rec.paragraphs)) return null
  const text = rec.paragraphs
    .flatMap((p) => (Array.isArray(asRecord(p).runs) ? (asRecord(p).runs as unknown[]) : []))
    .map((r) => (typeof asRecord(r).text === 'string' ? (asRecord(r).text as string) : ''))
    .join('')
  return text.trim() ? text : null
}

/** Lower-cased text without spaces or punctuation, so "A · B" and "A（B）" compare equal. */
function normalizeText(text: string): string {
  return text.toLowerCase().replace(/[\s\p{P}\p{S}]+/gu, '')
}

const DUP_MIN_CHARS = 12
const DUP_MIN_PREFIX = 10
const DUP_PREFIX_SHARE = 0.6

/**
 * Two text boxes on one page that say (nearly) the same thing are almost
 * always an authoring slip — a subtitle restating the chart caption, a
 * heading pasted twice. Compared on normalized text: identical, or sharing a
 * long common prefix that covers most of the shorter one. Advice only.
 *
 * The pairwise pass is quadratic in the elements handed in, so feed it the
 * retained set only. `rawIdx[k]` is the element number to name for position k,
 * letting a caller that already dropped elements still cite the numbering the
 * model itself wrote.
 */
export function nearDuplicateTextWarnings(rawEls: unknown[]): string[] {
  return duplicateTextWarnings(
    rawEls,
    rawEls.map((_el, i) => i),
  )
}

function duplicateTextWarnings(els: readonly unknown[], rawIdx: readonly number[]): string[] {
  const texts: { i: number; text: string; norm: string }[] = []
  for (let k = 0; k < els.length; k++) {
    const text = rawElementText(els[k])
    if (text === null) continue
    const norm = normalizeText(text)
    if (norm.length >= DUP_MIN_CHARS) texts.push({ i: rawIdx[k]!, text, norm })
  }
  const out: string[] = []
  for (let a = 0; a < texts.length; a++) {
    for (let b = a + 1; b < texts.length; b++) {
      const x = texts[a]!
      const y = texts[b]!
      const shorter = Math.min(x.norm.length, y.norm.length)
      let prefix = 0
      while (prefix < shorter && x.norm[prefix] === y.norm[prefix]) prefix++
      const same = x.norm === y.norm
      if (!same && (prefix < DUP_MIN_PREFIX || prefix < shorter * DUP_PREFIX_SHARE)) continue
      const quote = (t: string) => (t.length > 40 ? `${t.slice(0, 40)}…` : t)
      out.push(
        `elements ${x.i} and ${y.i}: ${same ? 'identical' : 'near-duplicate'} text ("${quote(x.text)}" / "${quote(y.text)}"); merge them or make one say something else`,
      )
    }
  }
  return out
}

export interface BuildPageDeps {
  /** Downloads an image; null on failure (page continues without it) */
  fetchImage: (url: string) => Promise<{ bytes: Uint8Array; ext: string } | null>
  /** Decodes natural pixel size for cover-cropping; null skips the crop */
  imageDims?: (bytes: Uint8Array) => { width: number; height: number } | null
  /** Font metrics for the post-build text measurement; absent skips the box-height fix */
  fontMetrics?: FontMetricsProvider
}

/**
 * Post-build text box fit: lay out the just-built slide's text with the real layout engine
 * — on the reopened (parsed) model, the exact input the landed page will render from — and
 * grow too-short boxes to their content height. When a grown box expands into a lower
 * same-column sibling text box that was originally non-overlapping (within the same card or
 * canvas region), cascade-push the lower sibling down while staying inside its container.
 * Returns the re-saved bytes, or null when every box already fits.
 */
async function growTextBoxesToContent(
  bytes: Uint8Array,
  metrics: FontMetricsProvider,
): Promise<Uint8Array | null> {
  const opened = await openPptx(bytes)
  const slide = opened.deck.slides[0]
  if (!slide) return null
  const baseWidthPx = opened.deck.size.cx / EMU_PER_PX_96 // native px → vp.scale = 1
  const baseHeightPx = opened.deck.size.cy / EMU_PER_PX_96
  const canvasArea = baseWidthPx * baseHeightPx
  const rendered = buildRenderSlide(slide, opened.deck.size, { fitWidthPx: baseWidthPx, metrics })

  // Identify candidate card backing shapes (non-full-bleed shapes) so sibling push-down stays
  // scoped to the same card and never pushes a box past its enclosing card boundary.
  const cardShapes = rendered.nodes
    .filter((n) => {
      if (n.type !== 'shape') return false
      const area = n.box.w * n.box.h
      return area >= 4000 && area < canvasArea * 0.7
    })
    .map((n) => ({ id: n.sourceId, x: n.box.x, y: n.box.y, w: n.box.w, h: n.box.h, area: n.box.w * n.box.h }))

  const findEnclosingCard = (b: { x: number; y: number; w: number; h: number }) => {
    let best: (typeof cardShapes)[number] | undefined
    for (const c of cardShapes) {
      if (
        c.x <= b.x + 2 &&
        c.x + c.w >= b.x + b.w - 2 &&
        c.y <= b.y + 2 &&
        c.y + c.h >= b.y + b.h - 2
      ) {
        if (!best || c.area < best.area) best = c
      }
    }
    return best
  }

  interface TextBoxState {
    id: string
    el: TextElement
    x: number
    y: number
    w: number
    h: number
    origY: number
    origBottom: number
    needH: number
    anchor: 'top' | 'middle' | 'bottom'
    cardId: string | null
    maxBottom: number
    dirty: boolean
  }

  const states: TextBoxState[] = []
  for (const node of rendered.nodes) {
    if (node.type !== 'text' || !node.text) continue
    const el = slide.elements.find((e) => e.id === node.sourceId)
    if (el?.type !== 'text') continue
    const t = node.text
    const needH = Math.max(t.contentHeight, t.inkBottom ?? 0) + t.insets.t + t.insets.b
    const card = findEnclosingCard(node.box)
    states.push({
      id: node.sourceId,
      el: el as TextElement,
      x: node.box.x,
      y: node.box.y,
      w: node.box.w,
      h: node.box.h,
      origY: node.box.y,
      origBottom: node.box.y + node.box.h,
      needH,
      anchor: t.anchor,
      cardId: card?.id ?? null,
      maxBottom: card ? card.y + card.h - 2 : baseHeightPx - 8,
      dirty: false,
    })
  }

  // Process top-to-bottom so growing an upper heading/KPI cascades cleanly down the column.
  states.sort((a, b) => a.origY - b.origY || a.x - b.x)

  for (let i = 0; i < states.length; i++) {
    const cur = states[i]!
    const growPx = cur.needH - cur.h
    if (growPx >= 0.5) {
      cur.h = cur.needH
      if (cur.anchor === 'middle') cur.y = Math.max(0, cur.y - growPx / 2)
      else if (cur.anchor === 'bottom') cur.y = Math.max(0, cur.y - growPx)
      cur.dirty = true
    }

    if (!cur.dirty) continue
    const curBottom = cur.y + cur.h

    for (let j = i + 1; j < states.length; j++) {
      const other = states[j]!
      // Only push boxes that live in the same card (or both directly on the slide) and were originally below `cur`.
      if (other.cardId !== cur.cardId) continue
      if (other.origY < cur.origBottom - 2) continue
      const horizOverlap =
        Math.min(cur.x + cur.w, other.x + other.w) - Math.max(cur.x, other.x)
      if (horizOverlap < 0.35 * Math.min(cur.w, other.w)) continue

      const origGap = Math.max(0, other.origY - cur.origBottom)
      const minGap = Math.max(2, Math.min(10, origGap || 4))
      const neededY = curBottom + minGap
      if (other.y + 0.5 >= neededY) continue

      const effectiveOtherH = Math.max(other.h, other.needH)
      const maxY = Math.max(other.y, other.maxBottom - effectiveOtherH)
      const nextY = Math.min(neededY, maxY)
      if (nextY > other.y + 0.5) {
        other.y = nextY
        other.dirty = true
      }
    }
  }

  let changed = false
  for (const s of states) {
    if (!s.dirty) continue
    s.el.transform = {
      ...s.el.transform,
      offset: {
        ...s.el.transform.offset,
        y: Math.round(s.y * EMU_PER_PX_96),
        cy: Math.max(1, Math.round(s.h * EMU_PER_PX_96)),
      },
    }
    s.el.dirtyTransform = true
    changed = true
  }
  return changed ? savePptx(opened) : null
}

function toEngineParagraphs(paragraphs: SpecParagraph[]): Paragraph[] {
  return paragraphs.map((p) => {
    const inferredLanguage = inferTextLanguage(p.runs.map((r) => r.text).join(''))
    const runs: TextRun[] = p.runs.map((r) => {
      const resolvedFont = resolveFontForText(r.font, r.text)
      return {
        text: r.text,
        ...(r.lang || inferredLanguage ? { lang: r.lang || inferredLanguage } : {}),
        ...(r.sizePt ? { fontSize: r.sizePt } : {}),
        ...(r.bold ? { bold: true } : {}),
        ...(r.italic ? { italic: true } : {}),
        ...(r.color ? { color: r.color } : {}),
        ...(resolvedFont
          ? { fontFamily: resolvedFont, latinFont: resolvedFont, eaFont: resolvedFont }
          : {}),
      }
    })
    return {
      runs,
      ...(runs.some((run) => /^(zh|ja|ko)(-|$)/i.test(run.lang ?? ''))
        ? { eaLnBrk: true, hangingPunct: false }
        : {}),
      ...(p.align ? { align: p.align } : {}),
      ...(p.lineSpacingPct ? { lineHeight: p.lineSpacingPct } : {}),
      ...(p.spaceBeforePt !== undefined ? { spaceBefore: p.spaceBeforePt } : {}),
      ...(p.spaceAfterPt !== undefined ? { spaceAfter: p.spaceAfterPt } : {}),
      ...(p.bullet
        ? { bullet: { type: 'char' as const, char: '•' }, marL: 228600, indent: -228600 }
        : {}),
    }
  })
}

/**
 * Builds a one-slide PPTX from the spec. Elements are added in array order
 * (spec order = z-order); a background color becomes a full-bleed rect that
 * the landing pipeline's promoteSlideBackground lifts to the slide background.
 */
export async function buildPagePptx(
  spec: PageSpec,
  deps: BuildPageDeps,
  canvasW = SPEC_CANVAS_W,
): Promise<{ bytes: Uint8Array; imageFailures: string[]; imageWarnings: string[] }> {
  const opened = await openPptx(await createBlankPptx())
  const result = await addPageSpecElements(opened, 0, spec, deps, canvasW)
  promoteSlideBackground(opened.deck.slides[0]!, opened.deck.size)
  let bytes = await savePptx(opened)
  if (deps.fontMetrics) bytes = (await growTextBoxesToContent(bytes, deps.fontMetrics)) ?? bytes
  return { bytes, ...result }
}

/** Add editable content using the destination presentation's own dimensions and theme. */
export async function addPageSpecElements(
  opened: OpenedPptx,
  slideIndex: number,
  spec: PageSpec,
  deps: BuildPageDeps,
  canvasW = opened.deck.size.cx / EMU_PER_PX_96,
): Promise<{ imageFailures: string[]; imageWarnings: string[] }> {
  let slide = opened.deck.slides[slideIndex]
  if (!slide) throw new Error('The destination slide is missing.')
  const scale = opened.deck.size.cx / canvasW
  const toEmu = (px: number) => Math.round(px * scale)
  const anchorOf = (
    v: 'top' | 'middle' | 'bottom' | undefined,
    dflt: 't' | 'ctr',
  ): 't' | 'ctr' | 'b' => (v === 'top' ? 't' : v === 'middle' ? 'ctr' : v === 'bottom' ? 'b' : dflt)
  // Zero insets by default: the spec's boxes are exact; callers may opt into explicit px insets.
  const zeroInsets = { l: 0, t: 0, r: 0, b: 0 }
  const toInsetsEmu = (insets?: SpecInsets) =>
    insets
      ? {
          l: toEmu(insets.l ?? 0),
          t: toEmu(insets.t ?? 0),
          r: toEmu(insets.r ?? 0),
          b: toEmu(insets.b ?? 0),
        }
      : zeroInsets
  const toGradientPatch = (grad: SpecGradientFill) =>
    grad.type === 'radial'
      ? { stops: grad.stops, radial: true as const }
      : {
          stops: grad.stops,
          angle: Math.round(((((grad.angle ?? 90) % 360) + 360) % 360) * 60000),
        }
  const applyRotation = (
    target: { transform: { offset: { x: number; y: number; cx: number; cy: number }; rot: number; flipH: boolean; flipV: boolean }; dirtyTransform?: boolean },
    rotDeg?: number,
  ) => {
    if (!rotDeg) return
    const norm = ((rotDeg % 360) + 360) % 360
    if (norm === 0) return
    target.transform = { ...target.transform, rot: Math.round(norm * 60000) }
    target.dirtyTransform = true
  }
  const applyEffects = (elementId: string, item: { shadow?: SpecShadow; glow?: SpecGlow }) => {
    const patch: EffectsPatch = {}
    if (item.shadow) {
      patch.shadow = {
        color: item.shadow.color ?? '#00000040',
        blurRad: Math.round((item.shadow.blurPt ?? 10) * EMU_PER_PT),
        dist: Math.round((item.shadow.distPt ?? 4) * EMU_PER_PT),
        dirDeg: item.shadow.angleDeg ?? 90,
        ...(item.shadow.inner ? { inner: true } : {}),
      }
    }
    if (item.glow) {
      patch.glow = {
        color: item.glow.color,
        radius: Math.round((item.glow.radiusPt ?? 8) * EMU_PER_PT),
      }
    }
    if (patch.shadow || patch.glow) setElementEffects(slide, elementId, patch)
  }

  const imageFailures: string[] = []
  const imageWarnings: string[] = []
  const fetched = new Map<string, { bytes: Uint8Array; ext: string; attribution?: string } | null>()
  await Promise.all(
    [
      ...new Set(spec.elements.filter((e) => e.type === 'image').map((e) => (e as SpecImage).url)),
    ].map(async (url) => {
      try {
        fetched.set(
          url,
          isPptMasterAssetUrl(url) ? await loadPptMasterImage(url) : await deps.fetchImage(url),
        )
      } catch {
        fetched.set(url, null)
      }
    }),
  )

  if (spec.background) {
    if (typeof spec.background === 'string') {
      addElement(slide, {
        kind: 'rect',
        offset: { x: 0, y: 0, cx: opened.deck.size.cx, cy: opened.deck.size.cy },
        fillColor: spec.background,
      })
    } else {
      setSlideBackground(opened, slide, toGradientPatch(spec.background))
    }
  }

  for (const el of spec.elements) {
    const offset = {
      x: toEmu(el.x),
      y: toEmu(el.y),
      cx: Math.max(1, toEmu(el.w)),
      cy: Math.max(1, toEmu(el.h)),
    }
    if (el.type === 'image') {
      const img = fetched.get(el.url)
      if (!img) {
        imageFailures.push(el.url)
        continue
      }
      const pic = addPicture(opened, slide, {
        bytes: img.bytes,
        ext: img.ext,
        offset,
        ...(isPptMasterAssetUrl(el.url) && img.ext === 'svg' ? { trustedSvg: true } : {}),
        ...(img.attribution ? { descr: img.attribution } : {}),
        ...(el.shape ? { presetGeometry: el.shape } : {}),
        ...(el.adjustments ? { adjustments: el.adjustments } : {}),
      })
      if (!pic) {
        imageFailures.push(el.url)
        continue
      }
      applyRotation(pic, el.rotation)
      const dims = deps.imageDims?.(img.bytes) ?? null
      if (dims) {
        const crop = coverCropFractions(dims.width, dims.height, el.w, el.h)
        if (crop) {
          editPictureSrcRect(slide, pic.id, crop)
          const warning = heavyCropWarning(el, dims, crop)
          if (warning) imageWarnings.push(warning)
        }
      }
      if (el.opacity !== undefined && el.opacity < 1) setPictureOpacity(slide, pic.id, el.opacity)
      applyEffects(pic.id, el)
      continue
    }
    if (el.type === 'chart') {
      const inserted = addChart(opened, 0, {
        kind: el.kind,
        categories: el.categories,
        series: el.series,
        offset,
        ...(el.barDir ? { barDir: el.barDir } : {}),
        ...(el.title ? { title: el.title } : {}),
        ...(el.colorScheme ? { colorScheme: el.colorScheme } : {}),
        ...(el.pointColors ? { pointColors: el.pointColors } : {}),
        ...(el.legendPos ? { legendPos: el.legendPos } : {}),
        ...(el.dataLabels !== undefined ? { dataLabels: el.dataLabels } : {}),
        ...(el.gridlines !== undefined ? { gridlines: el.gridlines } : {}),
        ...(el.catAxisTitle ? { catAxisTitle: el.catAxisTitle } : {}),
        ...(el.valAxisTitle ? { valAxisTitle: el.valAxisTitle } : {}),
        ...(el.gapWidthPct !== undefined ? { gapWidthPct: el.gapWidthPct } : {}),
        ...(el.holeSizePct !== undefined ? { holeSizePct: el.holeSizePct } : {}),
      })
      if (!inserted) throw new Error('Native chart insertion failed')
      slide = inserted.slide
      continue
    }
    if (el.type === 'table') {
      const cols = el.cells[0]!.length
      const total = el.columnWidths?.reduce((a, b) => a + b, 0)
      const result = addTable(opened, 0, {
        rows: el.cells.length,
        cols,
        offset,
        ...(total
          ? {
              colWidthsEmu: el.columnWidths!.map((w) =>
                Math.max(1, Math.round((offset.cx * w) / total)),
              ),
            }
          : {}),
      })
      if (!result) throw new Error('Native table insertion failed')
      slide = result.slide
      for (const [row, values] of el.cells.entries())
        for (const [col, value] of values.entries()) {
          const header = el.header !== false && row === 0
          if (
            !editTableCellText(
              slide,
              result.elementId,
              row,
              col,
              toEngineParagraphs([
                {
                  runs: [
                    {
                      text: value,
                      sizePt: el.sizePt ?? 13,
                      font: el.font ?? 'Arial',
                      bold: header,
                      color: header ? (el.headerColor ?? '#334155') : (el.bodyColor ?? '#0F172A'),
                    },
                  ],
                },
              ]),
            )
          )
            throw new Error('Native table cell insertion failed')
        }
      editTableStyle(slide, result.elementId, {
        firstRow: el.header !== false,
        bandRow: false,
        shadingColor: el.bodyFill ?? '#FFFFFF',
        borderPreset: el.borderPreset ?? 'horizontal',
        borderColor: el.borderColor ?? '#CBD5E1',
        borderWidthEmu: Math.round((el.borderWidthPt ?? 0.75) * EMU_PER_PT),
      })
      if (el.header !== false)
        editTableStyle(slide, result.elementId, {
          shadingColor: el.headerFill ?? '#F1F5F9',
          cells: Array.from({ length: cols }, (_, col) => ({ row: 0, col })),
        })
      continue
    }
    if (el.type === 'text') {
      const added = addElement(slide, {
        kind: 'textbox',
        offset,
        paragraphs: toEngineParagraphs(el.paragraphs),
        bodyPr: {
          wrap: 'square',
          anchor: anchorOf(el.valign, 't'),
          insetsEmu: toInsetsEmu(el.insets),
        },
      })
      applyRotation(added, el.rotation)
      applyEffects(added.id, el)
      continue
    }
    const solidFill = typeof el.fill === 'string' ? el.fill : undefined
    const added = addElement(slide, {
      kind: el.shape === 'custom' ? 'rect' : el.shape,
      offset,
      ...(solidFill ? { fillColor: solidFill } : {}),
      ...(el.stroke
        ? {
            stroke: {
              color: el.stroke.color,
              widthEmu: Math.round(el.stroke.widthPt * EMU_PER_PT),
            },
          }
        : {}),
      ...(el.flipH ? { flipH: true } : {}),
      ...(el.flipV ? { flipV: true } : {}),
      ...(el.adjustments ? { adjustments: el.adjustments } : {}),
      ...(el.paragraphs ? { paragraphs: toEngineParagraphs(el.paragraphs) } : {}),
      ...(el.paragraphs
        ? {
            bodyPr: {
              wrap: 'square',
              anchor: anchorOf(el.valign, 'ctr'),
              insetsEmu: toInsetsEmu(el.insets),
            },
          }
        : {}),
    })
    applyRotation(added, el.rotation)
    if (el.customPath) {
      const geom = svgPathToCustGeom(el.customPath, el.w, el.h, offset.cx, offset.cy)
      if (geom) setShapeCustomGeometry(slide, added.id, geom)
    }
    if (el.fill && typeof el.fill === 'object') {
      setElementFill(opened, slide, added.id, toGradientPatch(el.fill))
    }
    applyEffects(added.id, el)
  }

  return { imageFailures, imageWarnings }
}

/** Below this share of the source left visible, the center crop is reported (a square photo in a 16:9 banner keeps 56% and passes). */
export const HEAVY_CROP_KEEP = 0.5

/**
 * A box whose aspect is far from the picture's throws most of the picture
 * away: a 1200×1500 product shot in a 314×96 strip shows a quarter of it, cut
 * through the middle. The build still lands it (cover-crop never distorts),
 * but the author should hear about it.
 */
function heavyCropWarning(
  el: SpecImage,
  dims: { width: number; height: number },
  crop: { l: number; t: number; r: number; b: number },
): string | null {
  const kept = (1 - crop.l - crop.r) * (1 - crop.t - crop.b)
  if (kept >= HEAVY_CROP_KEEP) return null
  const axis = crop.t > 0 ? 'top and bottom' : 'left and right'
  return `image ${el.url}: the ${Math.round(el.w)}×${Math.round(el.h)} box shows only ${Math.round(kept * 100)}% of the ${dims.width}×${dims.height} picture (center crop, ${axis} cut off); size the box nearer the picture's aspect ratio or crop the file first`
}

import type { PageSpec, SpecElement, SpecGradientFill, SpecParagraph } from './page-spec'
import { expandLayoutContainers } from './layout-compiler'
import type { SlideVisualTheme } from './ppt-master-resources'

const HAS_CJK_RE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u

/** Latin-only fonts that cause degraded CJK fallback when applied to Chinese/Japanese/Korean decks. */
const LATIN_ONLY_FONTS = new Set([
  'arial',
  'helvetica',
  'helvetica neue',
  'calibri',
  'segoe ui',
  'inter',
  'roboto',
  'open sans',
  'lato',
  'montserrat',
  'poppins',
  'georgia',
  'times new roman',
  'cambria',
  'verdana',
  'tahoma',
  'trebuchet ms',
  'sf pro',
  'sf pro display',
  'sf pro text',
  'avenir',
  'futura',
  'garamond',
  'consolas',
  'menlo',
  'monaco',
  'fira code',
  'jetbrains mono',
])

const DEFAULT_CJK_FONT = 'Microsoft YaHei'

function isLatinOnlyFont(font: string | undefined): boolean {
  return !!font && LATIN_ONLY_FONTS.has(font.trim().toLowerCase())
}

/**
 * Pick a script-safe font for text runs: pure Latin text retains the exact requested
 * font, while CJK text avoids Latin-only fonts like Arial/Calibri that trigger degraded fallback.
 */
export function resolveFontForText(
  font: string | undefined,
  text: string,
  fallbackFont?: string,
): string | undefined {
  if (!font) return undefined
  if (!HAS_CJK_RE.test(text) || !isLatinOnlyFont(font)) return font
  if (fallbackFont && !isLatinOnlyFont(fallbackFont)) return fallbackFont
  return DEFAULT_CJK_FONT
}

function themeFontForText(themeFont: string, text: string, explicitFont?: string): string {
  return resolveFontForText(themeFont, text, explicitFont) ?? themeFont
}

function rgb(color: string) {
  return [1, 3, 5].map((index) => parseInt(color.slice(index, index + 2), 16) / 255)
}
function lum(color: string) {
  return rgb(color)
    .map((v) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4))
    .reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i]!, 0)
}
function contrast(a: string, b: string) {
  const x = lum(a),
    y = lum(b)
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)
}
function saturated(color: string) {
  const v = rgb(color)
  return Math.max(...v) - Math.min(...v) > 0.16
}
function splitColor(color: unknown, fallback: string): { rgb6: string; alpha: string } {
  if (typeof color === 'string') {
    const m = /^#([0-9a-f]{6})([0-9a-f]{2})?$/i.exec(color.trim())
    if (m) return { rgb6: `#${m[1]!.toUpperCase()}`, alpha: m[2] ? m[2].toUpperCase() : '' }
  }
  return { rgb6: fallback, alpha: '' }
}
function hex(color: unknown, fallback: string) {
  return splitColor(color, fallback).rgb6
}
function fillColorSample(fill: string | SpecGradientFill | undefined): string | undefined {
  if (!fill) return undefined
  return typeof fill === 'string' ? fill : fill.stops[0]?.color
}
function readable(preferred: string, background: string) {
  if (contrast(preferred, background) >= 4.5) return preferred
  return contrast('#111827', background) > contrast('#FFFFFF', background) ? '#111827' : '#FFFFFF'
}
function blendHex(a: string, b: string, ratio: number): string {
  const ra = rgb(a),
    rb = rgb(b)
  const ch = [0, 1, 2].map((i) =>
    Math.round(Math.max(0, Math.min(255, (ra[i]! * (1 - ratio) + rb[i]! * ratio) * 255)))
      .toString(16)
      .padStart(2, '0'),
  )
  return `#${ch.join('')}`.toUpperCase()
}
export function visualThemeGuide(theme: SlideVisualTheme) {
  const cjkHint =
    isLatinOnlyFont(theme.titleFont) || isLatinOnlyFont(theme.bodyFont)
      ? ' For Chinese/CJK text, pair with Microsoft YaHei / PingFang SC / Noto Sans SC instead of Latin-only fonts like Arial.'
      : ''
  return `Selected visual style: background ${theme.background}; surface ${theme.surface}; text ${theme.foreground}; primary ${theme.accent}; secondary ${theme.secondary}; chart palette ${theme.palette.join(', ')}; title font ${theme.titleFont}; body font ${theme.bodyFont}.${cjkHint} Preserve the user's selected layout geometry. Adapt text contrast and font hierarchy without changing the approved narrative.`
}

/** Retheme native elements without importing any sample content or altering
 * page geometry. This is the actual style layer, not merely a model prompt. */
export function applySlideVisualTheme(input: PageSpec, theme: SlideVisualTheme): PageSpec {
  const spec = structuredClone(input)
  spec.elements = expandLayoutContainers(spec.elements).elements as SpecElement[]
  const backdrop = spec.elements.find(
    (el) =>
      el.type === 'shape' && el.fill && el.x < 20 && el.y < 20 && el.w * el.h >= 1280 * 720 * 0.86,
  )
  const sourceBg = hex(
    fillColorSample(spec.background) ??
      (backdrop?.type === 'shape' ? fillColorSample(backdrop.fill) : undefined),
    '#FFFFFF',
  )
  const targetBg = hex(theme.background, '#FFFFFF')
  const surface = hex(theme.surface, targetBg)
  const foreground = hex(theme.foreground, '#1E293B')
  const accent = hex(theme.accent, '#2563EB')
  const secondary = hex(theme.secondary, accent)
  const palette = [...new Set([accent, secondary, ...theme.palette.map((c) => hex(c, accent))])]
  const mapped = new Map<string, string>()
  function remapHex(value: string | undefined): string | undefined {
    if (!value) return undefined
    const { rgb6: c, alpha } = splitColor(value, sourceBg)
    let out: string
    if (c === sourceBg) out = targetBg
    else if (saturated(c)) {
      if (!mapped.has(c)) mapped.set(c, palette[mapped.size % palette.length]!)
      out = mapped.get(c)!
    } else if (Math.abs(lum(c) - lum(sourceBg)) < 0.25) out = surface
    else
      out =
        lum(c) < lum(sourceBg)
          ? lum(targetBg) > 0.5
            ? foreground
            : surface
          : lum(targetBg) < 0.5
            ? foreground
            : surface
    return alpha ? `${out}${alpha}` : out
  }
  function remapFill(value: string | SpecGradientFill | undefined): string | SpecGradientFill | undefined {
    if (!value) return undefined
    if (typeof value === 'string') return remapHex(value)
    return {
      ...value,
      stops: value.stops.map((s) => ({ pos: s.pos, color: remapHex(s.color) ?? targetBg })),
    }
  }
  function underlying(el: SpecElement, index: number): string {
    const ownSample = el.type === 'shape' ? fillColorSample(el.fill) : undefined
    if (ownSample) {
      const { rgb6, alpha } = splitColor(ownSample, targetBg)
      if (!alpha || parseInt(alpha, 16) >= 160) return rgb6
    }
    const x = el.x + el.w / 2,
      y = el.y + el.h / 2
    for (let i = index - 1; i >= 0; i--) {
      const p = spec.elements[i]
      if (p?.type === 'shape' && p.fill && x >= p.x && x <= p.x + p.w && y >= p.y && y <= p.y + p.h) {
        const sample = fillColorSample(p.fill)
        if (!sample) continue
        const { rgb6, alpha } = splitColor(sample, targetBg)
        if (!alpha || parseInt(alpha, 16) >= 160) return rgb6
      }
    }
    return targetBg
  }
  function paragraphs(rows: SpecParagraph[], el: SpecElement, background: string) {
    const large = el.y < 240 && rows.some((p) => p.runs.some((r) => (r.sizePt ?? 0) >= 26))
    const allText = rows.map((p) => p.runs.map((r) => r.text).join('')).join('')
    for (const row of rows)
      for (const r of row.runs) {
        const { rgb6: original, alpha } = splitColor(r.color, foreground)
        const preferred = saturated(original) ? accent : foreground
        const safe = readable(preferred, background)
        r.color = alpha ? `${safe}${alpha}` : safe
        r.font = themeFontForText(large ? theme.titleFont : theme.bodyFont, r.text || allText, r.font)
      }
  }
  spec.background =
    spec.background && typeof spec.background === 'object'
      ? (remapFill(spec.background) as SpecGradientFill)
      : targetBg
  const subtleBorder = blendHex(surface, foreground, lum(targetBg) < 0.5 ? 0.24 : 0.18)
  for (const [index, el] of spec.elements.entries()) {
    if (el.type === 'shape') {
      const full = el.x < 20 && el.y < 20 && el.w * el.h >= 1280 * 720 * 0.86
      if (el.fill) {
        if (full && typeof el.fill === 'string') {
          const { alpha } = splitColor(el.fill, targetBg)
          el.fill = alpha ? `${targetBg}${alpha}` : targetBg
        } else el.fill = remapFill(el.fill)
      }
      if (el.stroke) {
        const remappedStroke = remapHex(el.stroke.color)
        const { rgb6: sRgb, alpha: sAlpha } = splitColor(remappedStroke, secondary)
        el.stroke.color = sRgb === targetBg ? `${secondary}${sAlpha}` : (remappedStroke ?? secondary)
      }
      if (el.glow) el.glow.color = remapHex(el.glow.color) ?? accent
      if (el.paragraphs) paragraphs(el.paragraphs, el, underlying(el, index))
    } else if (el.type === 'text') {
      if (el.glow) el.glow.color = remapHex(el.glow.color) ?? accent
      paragraphs(el.paragraphs, el, underlying(el, index))
    } else if (el.type === 'image') {
      if (el.glow) el.glow.color = remapHex(el.glow.color) ?? accent
    } else if (el.type === 'chart') el.colorScheme = palette
    else if (el.type === 'table') {
      const tableText = el.cells.map((r) => r.join('')).join('')
      el.font = themeFontForText(theme.bodyFont, tableText, el.font)
      el.headerFill = accent
      el.headerColor = readable(foreground, accent)
      el.bodyFill = surface
      el.bodyColor = readable(foreground, surface)
      el.borderColor = subtleBorder
    }
  }
  return spec
}

const xml = (value: unknown) =>
  String(value ?? '').replace(
    /[&<>"']/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[c]!,
  )

/** UI-only thumbnail for the existing built-in native layouts. The spec
 * itself supplies the actual geometry and palette. No model/image provider. */
export function nativeTemplatePreview(spec: PageSpec) {
  const out = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720"><rect width="1280" height="720" fill="${xml(fillColorSample(spec.background) ?? '#FFFFFF')}"/>`,
  ]
  const text = (el: SpecElement, rows: SpecParagraph[]) => {
    let y = el.y
    for (const p of rows) {
      const s = p.runs.map((r) => r.text).join('')
      const first = p.runs[0]
      const size = ((first?.sizePt ?? 18) * 4) / 3
      y += size * 1.2
      if (y > el.y + el.h) break
      const anchor = p.align === 'center' ? 'middle' : p.align === 'right' ? 'end' : 'start'
      const x = anchor === 'middle' ? el.x + el.w / 2 : anchor === 'end' ? el.x + el.w : el.x
      out.push(
        `<text x="${x}" y="${y}" font-size="${size}" font-family="${xml(first?.font ?? 'Arial')}" font-weight="${first?.bold ? '700' : '400'}" fill="${xml(first?.color ?? '#334155')}" text-anchor="${anchor}">${xml(s)}</text>`,
      )
    }
  }
  for (const el of spec.elements) {
    if (el.type === 'shape') {
      const f = xml(fillColorSample(el.fill) ?? 'none'),
        stroke = xml(el.stroke?.color ?? 'none'),
        sw = el.stroke?.widthPt ?? 0
      if (el.shape === 'ellipse')
        out.push(
          `<ellipse cx="${el.x + el.w / 2}" cy="${el.y + el.h / 2}" rx="${el.w / 2}" ry="${el.h / 2}" fill="${f}" stroke="${stroke}" stroke-width="${sw}"/>`,
        )
      else if (el.shape === 'line' || el.shape === 'lineArrow')
        out.push(
          `<line x1="${el.x}" y1="${el.y}" x2="${el.x + el.w}" y2="${el.y + el.h}" stroke="${stroke}" stroke-width="${sw}"/>`,
        )
      else
        out.push(
          `<rect x="${el.x}" y="${el.y}" width="${el.w}" height="${el.h}" rx="${el.shape === 'roundRect' ? 12 : 0}" fill="${f}" stroke="${stroke}" stroke-width="${sw}"/>`,
        )
      if (el.paragraphs) text(el, el.paragraphs)
    } else if (el.type === 'text') text(el, el.paragraphs)
    else
      out.push(
        `<rect x="${el.x}" y="${el.y}" width="${el.w}" height="${el.h}" fill="#DCE3EC" stroke="#94A3B8" stroke-dasharray="8 5"/>`,
      )
  }
  out.push('</svg>')
  return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(out.join(''))
}

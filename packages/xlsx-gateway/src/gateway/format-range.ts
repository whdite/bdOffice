import type { CellFormatPatch, FillPatch, StyleColorInput } from '../domain/workbook-dsl'
import { normalizeStyleColor, type FillSpec, type StyleColor } from '../domain/style-color'
import type { WorkbookStyleEdit } from '../shared/edit-schemas'

/** DSL format patch → the gateway's style delta (the app does this via Univer's style model). */
export function patchToStyleEdit(p: CellFormatPatch): WorkbookStyleEdit {
  const out: Record<string, unknown> = {}
  for (const k of ['bold', 'italic', 'underline', 'strikethrough', 'wrapText'] as const) {
    if (p[k] !== undefined) out[k] = p[k] ?? false
  }
  if (p.fontFamily) out.fontFamily = p.fontFamily
  if (typeof p.fontSize === 'number') out.fontSize = p.fontSize
  if (p.fontColor !== undefined) out.fontColor = styleColor(p.fontColor)
  if (p.fill !== undefined) out.fill = p.fill === null ? null : fillSpec(p.fill)
  else if (p.fillColor !== undefined) out.fillColor = styleColor(p.fillColor)
  if (p.numberFormat !== undefined) out.numberFormat = p.numberFormat ?? 'General'
  if (p.horizontalAlign) out.horizontalAlignment = p.horizontalAlign
  if (p.verticalAlign) out.verticalAlignment = p.verticalAlign
  if (p.indent !== undefined) out.indent = p.indent ?? 0
  if (p.textRotation !== undefined) {
    const r = p.textRotation
    // DSL: -90 (clockwise) … 90 (counterclockwise) or 'vertical'; OOXML: 0-90 ccw, 91-180 = clockwise + 90, 255 stacked
    out.textRotation = r === null ? 0 : r === 'vertical' ? 255 : r >= 0 ? r : 90 - r
  }
  if (p.border) {
    const edge =
      p.border.type === 'none'
        ? null
        : {
            style: 'thin' as const,
            ...(p.border.color ? { color: normalizeStyleColor(p.border.color) } : {}),
          }
    const sides =
      p.border.type === 'all' || p.border.type === 'none'
        ? ['Top', 'Bottom', 'Left', 'Right']
        : [p.border.type[0]!.toUpperCase() + p.border.type.slice(1)]
    for (const side of sides) out[`border${side}`] = edge
  }
  return out as WorkbookStyleEdit
}

function styleColor(color: StyleColorInput | null): StyleColor | null {
  return color === null ? null : normalizeStyleColor(color)
}

function fillSpec(fill: FillPatch): FillSpec {
  if ('gradient' in fill) {
    return {
      gradient: {
        ...fill.gradient,
        stops: fill.gradient.stops.map((stop) => ({
          position: stop.position,
          color: normalizeStyleColor(stop.color),
        })),
      },
    }
  }
  return {
    pattern: fill.pattern,
    fg: normalizeStyleColor(fill.fg),
    ...(fill.bg === undefined ? {} : { bg: normalizeStyleColor(fill.bg) }),
  }
}

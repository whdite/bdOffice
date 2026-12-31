import { parseRange, formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import { worksheetPresentation } from '@genoffice/xlsx-gateway/domain/worksheet-presentation'
import type { CellEdit, SheetStructuralOps } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import { patchToStyleEdit } from '@genoffice/xlsx-gateway/gateway/format-range'
import { WORKBOOK_FORMAT_SCHEMA } from '../../shared/workbook-tool-schema'

export const workbookBatchFields = {
  columnWidths: {
    type: 'array',
    minItems: 1,
    maxItems: 256,
    items: { type: 'number', minimum: 4, maximum: 120 },
    description:
      'Excel character widths, left to right starting at the first written column. For new files omitted widths are estimated.',
  },
  formats: {
    type: 'array',
    minItems: 1,
    maxItems: 48,
    description:
      'Ordered style patches within the written rectangle, including headers, totals and numberFormat. Later properties override earlier ones.',
    items: {
      type: 'object',
      properties: { range: { type: 'string', minLength: 1 }, format: WORKBOOK_FORMAT_SCHEMA },
      required: ['range', 'format'],
      additionalProperties: false,
    },
  },
}

export function suggestedWidths(rows: readonly (readonly unknown[])[]) {
  const widths: number[] = []
  for (const row of rows)
    row.forEach((v, i) => {
      const text = String(v ?? '')
      const measured =
        text.startsWith('=') || typeof v === 'number'
          ? 17
          : [...text.slice(0, 60)].reduce((n, c) => n + (c.charCodeAt(0) > 127 ? 2 : 1), 2)
      widths[i] = Math.max(widths[i] ?? 12, Math.min(46, measured))
    })
  return widths
}

/** Merge styles and values by address before writing the archive once. Never extend an edit
 * to unrelated cells or create formula dependencies by interpreting style text as values. */
export function planWorkbookBatch(
  sheetName: string,
  edits: CellEdit[],
  input: Record<string, unknown>,
  bounds: ReturnType<typeof parseRange>,
  defaults: number[] = [],
): { edits: CellEdit[]; sizing: SheetStructuralOps[] } {
  const { startColumn } = bounds
  const { widths, formats } = worksheetPresentation(sheetName, input, bounds, defaults)
  const sizing: SheetStructuralOps[] = widths.length
    ? [
        {
          sheetName,
          ops: widths.map((w, i) => ({
            kind: 'set-col-size',
            start: startColumn + i,
            end: startColumn + i,
            size: Math.round(w * 256) / 256,
          })),
        },
      ]
    : []
  if (!formats.length) return { edits, sizing }
  const byAddress = new Map(edits.map((e) => [formatAddress(e.row, e.column), e]))
  for (const op of formats) {
    const b = parseRange(op.range)
    const delta = patchToStyleEdit(op.format)
    for (let r = b.startRow; r <= b.endRow; r++)
      for (let c = b.startColumn; c <= b.endColumn; c++) {
        const key = formatAddress(r, c)
        const cell = byAddress.get(key) ?? {
          sheetName,
          row: r,
          column: c,
          writeValue: false,
          cell: { value: null },
        }
        const style = { ...cell.style, ...delta }
        if (delta.fill !== undefined) delete style.fillColor
        else if (delta.fillColor !== undefined) delete style.fill
        byAddress.set(key, { ...cell, style })
      }
  }
  return { edits: [...byAddress.values()], sizing }
}

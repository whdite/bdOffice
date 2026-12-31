import { columnLabel, parseRange, type RangeBounds } from './cell-address'
import {
  workbookOperationSchema,
  type FormatRangeOperation,
  type WorkbookOperation,
} from './workbook-dsl'

/** Validate the entire batch against the requested rectangle before either host changes a cell. */
export function worksheetPresentation(
  sheetName: string,
  input: Record<string, unknown>,
  bounds: RangeBounds,
  defaults: number[] = [],
) {
  const { startRow, startColumn, endRow, endColumn } = bounds
  const width = endColumn - startColumn + 1
  if (
    input.columnWidths !== undefined &&
    (!Array.isArray(input.columnWidths) ||
      !input.columnWidths.length ||
      input.columnWidths.length > Math.min(256, width) ||
      input.columnWidths.some(
        (n) => typeof n !== 'number' || !Number.isFinite(n) || n < 4 || n > 120,
      ))
  )
    throw Error(
      'columnWidths must contain 1 to ' +
        Math.min(256, width) +
        ' numeric character widths between 4 and 120.',
    )
  const widths = [...defaults]
  if (Array.isArray(input.columnWidths)) input.columnWidths.forEach((n, i) => (widths[i] = n))
  const formats: FormatRangeOperation[] = []
  if (input.formats === undefined) return { formats, widths }
  if (!Array.isArray(input.formats) || !input.formats.length || input.formats.length > 48)
    throw Error('Use 1–48 format ranges.')
  let total = 0
  for (const row of input.formats) {
    const op = workbookOperationSchema.parse({
      op: 'format_range',
      sheetId: sheetName,
      range: row?.range,
      format: row?.format,
    })
    if (op.op !== 'format_range') throw Error('Invalid style patch.')
    const b = parseRange(op.range)
    if (
      b.startRow < startRow ||
      b.startColumn < startColumn ||
      b.endRow > endRow ||
      b.endColumn > endColumn
    )
      throw Error('Style range outside the written rectangle: ' + op.range)
    total += (b.endRow - b.startRow + 1) * (b.endColumn - b.startColumn + 1)
    if (total > 50000) throw Error('Split style patches into smaller batches.')
    formats.push(op)
  }
  return { formats, widths }
}

export function livePresentationOperations(
  sheetId: string,
  input: Record<string, unknown>,
  bounds: RangeBounds,
): WorkbookOperation[] {
  const { formats, widths } = worksheetPresentation(sheetId, input, bounds)
  const sizes: WorkbookOperation[] = widths.map((w, i) => ({
    op: 'set_col_width',
    sheetId,
    column: columnLabel(bounds.startColumn + i),
    count: 1,
    widthPx: Math.round(w * 7),
  }))
  return [...formats, ...sizes]
}

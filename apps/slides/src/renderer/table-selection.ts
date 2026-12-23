export interface TableCellAddress {
  row: number
  col: number
}
export interface TableSelection {
  sourceId: string
  anchor: TableCellAddress
  focus: TableCellAddress
}
export function tableSelection(
  sourceId: string,
  cell: TableCellAddress,
  prior?: TableSelection | null,
): TableSelection {
  const point = { row: cell.row, col: cell.col }
  return { sourceId, anchor: prior?.sourceId === sourceId ? prior.anchor : point, focus: point }
}
export function selectionBounds(selection: TableSelection) {
  const { anchor, focus } = selection
  const top = Math.min(anchor.row, focus.row)
  const left = Math.min(anchor.col, focus.col)
  const bottom = Math.max(anchor.row, focus.row)
  const right = Math.max(anchor.col, focus.col)
  return { top, left, bottom, right, rows: bottom - top + 1, cols: right - left + 1 }
}
export function containsCell(selection: TableSelection, cell: TableCellAddress): boolean {
  const { top, left, bottom, right } = selectionBounds(selection)
  return cell.row >= top && cell.row <= bottom && cell.col >= left && cell.col <= right
}
export function menuSelection(
  id: string,
  cell: TableCellAddress,
  prior?: TableSelection | null,
): TableSelection {
  return prior?.sourceId === id && containsCell(prior, cell) ? prior : tableSelection(id, cell)
}

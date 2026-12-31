import type { Selection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'

export type CellSpan = { from: number; to: number }

/** ProseMirror puts the head cell first. Never use the bounding interval
 * for a column: the paragraphs between the first and last cells belong to
 * other columns. Each selected cell appears once, including merged cells. */
export function selectedCells(selection: Selection): CellSpan[] | undefined {
  if (!(selection instanceof CellSelection)) return
  return selection.ranges
    .map(({ $from, $to }) => ({ from: $from.pos, to: $to.pos }))
    .sort((a, b) => a.from - b.from)
}

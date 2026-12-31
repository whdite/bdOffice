import type { Editor } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import { TableMap } from '@tiptap/pm/tables'
import { selectedCells, type CellSpan } from '../editor/cell-selection-ranges'
import { redactTextBetween, type RedactableNode } from './redact-view'

function cellText(doc: Node, span: CellSpan) {
  const cell = doc.nodeAt(span.from - 1)
  if (
    !cell ||
    cell.content.size !== span.to - span.from ||
    !['cell', 'header_cell'].includes(cell.type.spec.tableRole)
  )
    return ''
  return redactTextBetween(cell.toJSON() as RedactableNode, 0, cell.content.size, ' ')
}

/** Use only each cell's subtree, not one full document JSON walk per cell. */
export function selectedModelText(editor: Editor, selection = editor.state.selection): string {
  const { doc } = editor.state
  if (selection.empty) return ''
  const cells = selectedCells(selection)
  const text = cells
    ? cells.map((r) => cellText(doc, r)).join(' ')
    : redactTextBetween(editor.getJSON() as RedactableNode, selection.from, selection.to, ' ')
  return text.replace(/\s+/g, ' ').trim()
}

export function selectedCellContext(doc: Node, cells: readonly CellSpan[], maxChars = 24000) {
  const first = cells[0]
  if (!first) return ''
  const $pos = doc.resolve(first.from)
  if ($pos.depth < 3 || $pos.node(-2).type.spec.tableRole !== 'table') return ''
  const start = $pos.start(-2)
  const grid = TableMap.get($pos.node(-2))
  const lines: string[] = []
  let cost = 0,
    slot = 0
  for (const cell of cells) {
    // In a table with rowspans, walk the grid once, skipping occupied slots.
    const target = cell.from - 1 - start
    while (slot < grid.map.length && grid.map[slot] !== target) slot++
    if (slot === grid.map.length) break
    const value = cellText(doc, cell)
    const text = JSON.stringify({
      row: Math.floor(slot / grid.width),
      col: slot % grid.width,
      text: value,
    })
    if (cost + text.length + 1 > maxChars) {
      lines.push(text.slice(0, Math.max(0, maxChars - cost - 1)) + '…')
      break
    }
    lines.push(text)
    cost += text.length + 1
    slot++
  }
  return lines.join('\n')
}

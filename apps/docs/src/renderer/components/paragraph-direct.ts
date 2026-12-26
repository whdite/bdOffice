import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import type { Node as PMNode } from '@tiptap/pm/model'
import {
  applyIndentDrag,
  indentMarkerPositions,
  snapIndentTwips,
  type BodyBounds,
  type IndentMarker,
  type ParagraphIndents,
} from './Ruler'

export type LayoutHandle = IndentMarker | 'before' | 'after'
export interface LayoutBase {
  indents: ParagraphIndents
  body: BodyBounds
  width: number
  before: number
  after: number
}
export interface SectionBoundary {
  lastBlockIndex: number
}

/** Produce a single paragraph patch, in twips, without editing on pointermove. */
export function paragraphDrag(
  base: LayoutBase,
  handle: LayoutHandle,
  distance: number,
  precise = false,
) {
  const attrs: Record<string, number | null | boolean> = {}
  if (handle === 'before' || handle === 'after') {
    const prop = handle === 'before' ? 'spaceBefore' : 'spaceAfter'
    const offset = base[handle] + (handle === 'before' ? -distance : distance)
    const step = precise ? 1 : 20
    const value = Math.max(0, Math.min(31680, Math.round(offset / step) * step))
    attrs[prop] = value
    attrs[prop + 'Auto'] = false
    return { attrs, value, delta: (value - base[handle]) * (handle === 'before' ? -1 : 1) }
  }
  const start = indentMarkerPositions(base.indents, base.body)[handle]
  const change = applyIndentDrag(
    handle,
    base.indents,
    start + snapIndentTwips(distance, !precise),
    base.body,
    base.width,
  )
  for (const [key, value] of Object.entries(change.attrs)) attrs[key] = Math.round(value)
  if (handle === 'firstLine' || handle === 'hanging') attrs.indentFirstLineChars = null
  const delta = indentMarkerPositions(change.indents, base.body)[handle] - start
  const value = handle === 'hanging' ? -change.indents.firstLine : change.indents[handle]
  return { attrs, delta, value }
}

export function bodyText(node: PMNode | null | undefined): boolean {
  return (
    !!node &&
    node.isTextblock &&
    ['docParagraph', 'docHeading', 'docListItem'].includes(node.type.name)
  )
}
export function canReorder(
  doc: PMNode,
  from: number,
  to: number,
  sections: readonly SectionBoundary[],
) {
  if (from === to || Math.min(from, to) < 0 || Math.max(from, to) >= doc.childCount) return false
  const first = Math.min(from, to),
    last = Math.max(from, to)
  // A terminating paragraph owns the section properties. Do not detach
  // it from the preceding text, even when intervening edits changed indices.
  const boundaries = new Set(sections.slice(0, -1).map((s) => s.lastBlockIndex))
  for (let i = first; i <= last; i++) {
    const node = doc.child(i)
    if (
      !bodyText(node) ||
      node.attrs.locked ||
      node.attrs.sectPrChange ||
      boundaries.has(node.attrs.docxIndex ?? i) ||
      String(node.attrs.genXml ?? '').includes('<w:sectPr')
    )
      return false
  }
  return true
}

/** Reorder whole body paragraphs without flattening fields/marks, in one undo step.
 * Nested paragraphs, protected islands and section boundaries are never moved. */
export function reorderParagraph(
  editor: Editor,
  doc: PMNode,
  from: number,
  to: number,
  sections: readonly SectionBoundary[],
) {
  if (
    !editor.isEditable ||
    editor.isDestroyed ||
    editor.view.composing ||
    editor.state.doc !== doc ||
    !canReorder(doc, from, to, sections)
  )
    return false
  const first = Math.min(from, to),
    last = Math.max(from, to)
  const begin = doc.resolve(0).posAtIndex(first, 0)
  const end = doc.resolve(0).posAtIndex(last + 1, 0)
  const nodes = []
  for (let i = first; i <= last; i++) if (i !== from) nodes.push(doc.child(i))
  const target = doc.child(from)
  if (to < from) nodes.unshift(target)
  else nodes.push(target)
  const pos = (to < from ? begin : end - target.nodeSize) + 1
  const tr = closeHistory(editor.state.tr).replaceWith(begin, end, nodes)
  tr.setSelection(TextSelection.create(tr.doc, pos, pos + target.content.size))
  editor.view.dispatch(tr.scrollIntoView())
  editor.view.focus()
  return editor.state.doc !== doc
}

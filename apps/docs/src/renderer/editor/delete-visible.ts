import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'

const invisible = /[\u200b\ufeff\u2060\u00ad]/
const punctuation = /\p{P}/u
const clusters = new Intl.Segmenter(undefined, { granularity: 'grapheme' })

/** Chromium can discard an adjacent display:none span, or reinsert the entire
 * visible prefix, when it edits the DOM at a hidden DOCX run. Resolve that
 * boundary in the model instead. A page decoration is not a document offset. */
export function deleteAtInvisibleBoundary(editor: Editor, dir: -1 | 1): boolean {
  const { state, view } = editor
  const { selection } = state
  if (
    !editor.isEditable ||
    view.composing ||
    !(selection instanceof TextSelection) ||
    !selection.empty
  )
    return false
  const $pos = selection.$from
  const block = $pos.parent
  const caret = $pos.parentOffset
  if (!block.isTextblock || (dir < 0 ? caret === 0 : caret === block.content.size)) return false
  const hidden = (node: PmNode) =>
    node.marks.some((mark) => {
      if (mark.type.name === 'docTextStyle') return !!mark.attrs.vanish
      if (mark.type.name === 'del')
        return !!view.dom.closest(
          '.rev-display-none, .rev-display-simple, .rev-hide-insdel, .rev-balloon',
        )
      return mark.type.name === 'ins' && !!view.dom.closest('.rev-display-original')
    })
  const at = (offset: number) => {
    if (offset < 0 || offset >= block.content.size) return null
    const { node, index, offset: start } = block.childAfter(offset)
    if (!node?.isText) return null
    return { node, index, char: node.text![offset - start], start }
  }
  const left = at(caret - 1)
  const right = at(caret)
  // Keep ordinary typing, list/table keys, selection deletion, IME and the
  // editor's native joins on their existing paths.
  const nearHidden = (left && hidden(left.node)) || (right && hidden(right.node))
  const repeated = left && right && left.char === right.char && punctuation.test(left.char)
  const next = dir < 0 ? left : right
  if (!next || (!nearHidden && !repeated && !invisible.test(next.char))) return false

  const base = $pos.start()
  let edge = caret
  let skippedWordControl = false
  let target = next
  while (hidden(target.node) || invisible.test(target.char)) {
    if (hidden(target.node)) {
      edge = target.start + (dir < 0 ? 0 : target.node.nodeSize)
    } else {
      if (/[\u2060\u00ad]/.test(target.char)) skippedWordControl = true
      edge += dir
    }
    const adjacent = at(edge + (dir < 0 ? -1 : 0))
    if (!adjacent) {
      // Do not let the browser reach across a hidden run into an object,
      // another paragraph or the next table cell.
      if (!nearHidden) return false
      view.dispatch(state.tr.setSelection(TextSelection.create(state.doc, base + edge)))
      return true
    }
    target = adjacent
  }
  // Word joiners and discretionary hyphens can be intentional inside words.
  // Only step past them when the user is removing visible punctuation.
  if (skippedWordControl && !nearHidden && !punctuation.test(target.char)) return false
  if (editor.storage.trackChanges?.enabled && target.node.marks.some((m) => m.type.name === 'del'))
    return false

  // Unicode clusters can span differently formatted runs. Stop at inline
  // objects and invisible content, which must never be swallowed by a delete.
  let start = target.start
  let end = start + target.node.nodeSize
  for (let i = target.index - 1; i >= 0; i--) {
    const sibling = block.child(i)
    if (!sibling.isText || hidden(sibling)) break
    start -= sibling.nodeSize
  }
  for (let i = target.index + 1; i < block.childCount; i++) {
    const sibling = block.child(i)
    if (!sibling.isText || hidden(sibling)) break
    end += sibling.nodeSize
  }
  const text = block.textBetween(start, end)
  const cluster = clusters.segment(text).containing(edge - start - (dir < 0 ? 1 : 0))
  if (!cluster) return false
  const from = base + start + cluster.index
  const to = from + cluster.segment.length
  const tr = state.tr.delete(from, to)
  // Keep hidden text on its original side of the caret, including on undo.
  tr.setSelection(TextSelection.create(tr.doc, tr.mapping.map(selection.from, dir)))
  view.dispatch(tr.scrollIntoView())
  return true
}

import type { CellSpan } from './cell-selection-ranges'
import { Extension, type Editor } from '@tiptap/core'
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state'
import { AttrStep, type Step } from '@tiptap/pm/transform'

import { PERM_REGIONS_LOAD } from './perm-regions'
import { PHASED_APPEND } from './streaming-tail-guard'

/**
 * The AI panel's "Selection only" scope (genspark-ai/genoffice#3161): while the
 * agent runs a tool in that mode, every edit must stay inside the blocks the
 * user selected, so the rest of the document is unchanged byte for byte.
 *
 * The range is the span of the selected top-level blocks. It follows every
 * change (an insertion at either edge or inside widens it, so a block the AI
 * adds next to or within the selection stays editable). Edits are refused only
 * while `enforcing` is on: the panel turns it on around each tool call, so the
 * user's own typing elsewhere is never blocked.
 */
type GuardedRange = CellSpan & { cells?: readonly CellSpan[] }

export interface AiScopeGuardStorage {
  /** the scope in the current document, or null when no scoped run is set up */
  range: GuardedRange | null
  /** refuse edits outside `range` (only while an AI tool runs) */
  enforcing: boolean
  /** edits refused so far; a caller compares it around a change to tell a refused edit */
  blocked: number
}

declare module '@tiptap/core' {
  interface Storage {
    aiScopeGuard: AiScopeGuardStorage
  }
}

const pluginKey = new PluginKey('aiScopeGuard')

function stepInside(step: Step, range: { from: number; to: number }): boolean {
  if (step instanceof AttrStep) return step.pos >= range.from && step.pos < range.to
  const span = step as { from?: unknown; to?: unknown }
  if (typeof span.from === 'number' && typeof span.to === 'number') {
    return span.from >= range.from && span.to <= range.to
  }
  // document attributes and anything else without a range lie outside every scope
  return false
}

function mapScope(
  range: GuardedRange,
  map: { map(pos: number, assoc: number): number },
): GuardedRange {
  const mapSpan = (span: CellSpan) => {
    const from = map.map(span.from, -1)
    return { from, to: Math.max(from, map.map(span.to, 1)) }
  }
  if (!range.cells) return mapSpan(range)
  return { ...mapSpan(range), cells: range.cells.map(mapSpan) }
}

/** every step of `tr` stays inside `range` (mapped step by step through the transaction) */
export function aiScopeAllows(tr: Transaction, range: GuardedRange): boolean {
  if (!tr.docChanged) return true
  // a whole-document load (reload, AI rollback) and the streamed tail of a phased open are not edits
  if (tr.getMeta(PERM_REGIONS_LOAD) || tr.getMeta(PHASED_APPEND)) return true
  // follow-ups the editor appends to an allowed edit (normalizations)
  if (tr.getMeta('appendedTransaction')) return true
  let current = range
  for (let i = 0; i < tr.steps.length; i++) {
    const step = tr.steps[i]!
    if (
      current.cells
        ? !current.cells.some((cell) => stepInside(step, cell))
        : !stepInside(step, current)
    )
      return false
    const map = step.getMap()
    current = mapScope(current, map)
  }
  return true
}

export const AiScopeGuardExtension = Extension.create<object, AiScopeGuardStorage>({
  name: 'aiScopeGuard',
  addStorage() {
    return { range: null, enforcing: false, blocked: 0 }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    return [
      new Plugin({
        key: pluginKey,
        filterTransaction: (tr) => {
          const range = storage.range
          if (!storage.enforcing || !range || aiScopeAllows(tr, range)) return true
          storage.blocked += 1
          return false
        },
        // the range follows every change that went through, the user's included
        appendTransaction: (trs) => {
          const range = storage.range
          if (!range) return null
          let current = range
          for (const tr of trs) if (tr.docChanged) current = mapScope(current, tr.mapping)
          storage.range = current
          return null
        },
      }),
    ]
  },
})

/** set up the scope for a run: the span of top-level blocks `startIndex`..`endIndex` (inclusive) */
export function setAiScope(
  editor: Editor,
  startIndex: number,
  endIndex: number,
  exact?: CellSpan | null,
  cells?: readonly CellSpan[],
): void {
  const storage = editor.storage.aiScopeGuard
  if (!storage) return
  const doc = editor.state.doc
  let from = -1
  let to = -1
  let index = 0
  doc.forEach((node, offset) => {
    if (index === startIndex) from = offset
    if (index === endIndex) to = offset + node.nodeSize
    index++
  })
  if (cells) {
    const valid =
      from >= 0 && to >= from && cells.every((c) => c.from >= from && c.to <= to && c.from <= c.to)
    storage.range = { from, to, cells: valid ? cells : [] }
    storage.enforcing = false
    return
  }
  storage.range = from >= 0 && to >= from
    ? exact && exact.from >= from && exact.to <= to ? exact : { from, to }
    : null
  storage.enforcing = false
}

export function clearAiScope(editor: Editor): void {
  const storage = editor.storage.aiScopeGuard
  if (!storage) return
  storage.range = null
  storage.enforcing = false
}

/** the scoped range now, or null when no scoped run is set up */
export function aiScopeRange(editor: Editor): { from: number; to: number } | null {
  return editor.storage.aiScopeGuard?.range ?? null
}

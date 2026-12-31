import { PluginKey } from '@tiptap/pm/state'
import type { DecorationSet } from '@tiptap/pm/view'

// The layout extensions need to observe committed page turns without
// importing the pagination renderer (which loads those same extensions).
export const pageGapKey = new PluginKey<DecorationSet>('paginationGaps')

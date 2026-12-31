import { useCallback, useEffect, useMemo, useReducer, useRef } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import type {
  AnimationItem,
  LinkTargetOp,
  TransitionKind,
  ShapeKey,
  ShowTiming,
} from '../shared/ipc'

type Screen = 'stage' | 'presenter' | 'audience'
type PageData = {
  animations: AnimationItem[]
  transition: TransitionKind
  keys: ShapeKey[]
  timing: ShowTiming | null
  notes: string
  links: Map<string, LinkTargetOp>
  runLinks: Map<string, LinkTargetOp>
}

// One missing field must not disable motion or links on the rest of the deck.
async function field<T>(fetch: () => Promise<T>, fallback: T): Promise<T> {
  try {
    return await fetch()
  } catch {
    return fallback
  }
}
async function readPage(i: number, screen: Screen): Promise<PageData> {
  const api = window.slidesApi
  const [animations, transition, keys, timing, notes, links, runLinks] = await Promise.all([
    field(() => api.getAnimations(i), []),
    screen === 'presenter' ? ('none' as const) : field(() => api.getTransition(i), 'none'),
    screen === 'presenter' ? [] : field(() => api.getShapeKeys(i), []),
    screen === 'stage' ? field(() => api.getShowTiming(i), null) : null,
    screen === 'presenter' ? field(() => api.getNotes(i), '') : '',
    screen === 'stage' ? field(() => api.getSlideLinks(i), []) : [],
    screen === 'stage' ? field(() => api.getRunLinks(i), []) : [],
  ])
  return {
    animations,
    transition,
    keys,
    timing,
    notes,
    links: new Map(links.map((l) => [l.sourceId, l.target])),
    runLinks: new Map(
      runLinks.map((l) => [`${l.sourceId}:${l.paraIndex}:${l.runIndex}`, l.target]),
    ),
  }
}

/** The first page should never wait for metadata from hundreds of other
 * pages. Keep a small working set in play order, including hidden/custom
 * jumps. No page is dropped while a transition still uses its keys. */
export function useShowMetadata(
  slides: readonly RenderSlide[] | null,
  screen: Screen,
  index: number | undefined,
  next?: number,
  previous?: number,
  morphFrom?: number,
  following?: number,
) {
  const cache = useMemo(() => {
    const records = new Map<number, { promise: Promise<PageData>; value?: PageData }>()
    const ensure = (i: number) => {
      const entry = records.get(i)
      if (entry) return entry.promise
      const record: { promise: Promise<PageData>; value?: PageData } = {
        promise: readPage(i, screen),
      }
      records.set(i, record)
      void record.promise.then((data) => {
        record.value = data
      })
      return record.promise
    }
    return { records, ensure, peek: (i: number) => records.get(i)?.value }
  }, [slides, screen])
  const [, redraw] = useReducer((n) => n + 1, 0)
  const nav = useRef(0)
  useEffect(() => {
    return () => {
      nav.current++
    }
  }, [cache, index])
  useEffect(() => {
    if (index == null || !slides?.[index]) return
    let alive = true
    const visible = new Set([index, next, previous, following, morphFrom])
    for (const id of cache.records.keys()) if (!visible.has(id)) cache.records.delete(id)
    const refresh = !cache.peek(index)
    for (const id of visible) {
      if (id == null || !slides[id]) continue
      const loaded = cache.ensure(id)
      if (refresh && id === index)
        void loaded.then(() => {
          if (alive) redraw()
        })
    }
    return () => {
      alive = false
    }
  }, [slides, index, next, previous, following, morphFrom, cache])

  // Warm turns stay synchronous. A jump's transition and animation list
  // must be known before the player commits a new page. A later jump wins.
  const enter = useCallback(
    (target: number, commit: (page: PageData) => void) => {
      if (!slides?.[target]) return
      const token = ++nav.current
      const ready = cache.peek(target)
      if (ready) return commit(ready)
      // A rapid sequence of distant destinations should not pin every page.
      if (cache.records.size >= 6) {
        for (const key of cache.records.keys()) {
          if (
            key !== index &&
            key !== next &&
            key !== previous &&
            key !== following &&
            key !== morphFrom
          )
            cache.records.delete(key)
        }
      }
      void cache.ensure(target).then((page) => {
        if (nav.current === token) commit(page)
      })
    },
    [cache, slides, index, next, previous, following, morphFrom],
  )
  return { current: index == null ? undefined : cache.peek(index), getPage: cache.peek, enter }
}

/** When a wheel/click arrives while the first animation list is still in
 * flight, defer one advance until the player has committed the new list. */
export function usePendingAdvance(ready: boolean, pos: number, epoch: number, advance: () => void) {
  const pending = useRef<number | null>(null)
  const loadedAt = useRef(epoch)
  useEffect(() => {
    loadedAt.current = epoch
  }, [ready, pos]) // Snapshot only on load, never on playback progress.
  useEffect(() => {
    if (pending.current == null) return
    if (pending.current !== pos) pending.current = null
    else if (ready && epoch !== loadedAt.current) {
      pending.current = null
      advance()
    }
  }, [ready, pos, epoch, advance])
  return useCallback(() => {
    if (!ready || loadedAt.current === epoch) pending.current = pos
    else advance()
  }, [ready, epoch, pos, advance])
}

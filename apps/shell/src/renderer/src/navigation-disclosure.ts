import { useCallback, useState, useSyncExternalStore } from 'react'

const key = 'bigdog:ai-navigation:disclosure:v1'
type Preferences = Readonly<Record<string, boolean>>
let snapshot: Preferences | undefined
const empty: Preferences = {}
let memoryOnly = false
const subscribers = new Set<() => void>()
function read(): Preferences {
  if (memoryOnly) return snapshot ?? {}
  try {
    const value: unknown = JSON.parse(window.localStorage.getItem(key) ?? '{}')
    if (!value || typeof value !== 'object' || Array.isArray(value)) return {}
    return Object.fromEntries(Object.entries(value).filter(([, open]) => typeof open === 'boolean'))
  } catch {
    return snapshot ?? {}
  }
}
function current(): Preferences {
  return (snapshot ??= read())
}
function notify(): void {
  for (const subscriber of subscribers) subscriber()
}
function storageChanged(event: StorageEvent): void {
  if (event.key !== key && event.key !== null) return
  snapshot = read()
  notify()
}
function subscribe(subscriber: () => void): () => void {
  if (!subscribers.size) {
    snapshot = read()
    window.addEventListener('storage', storageChanged)
  }
  subscribers.add(subscriber)
  return () => {
    subscribers.delete(subscriber)
    if (!subscribers.size) window.removeEventListener('storage', storageChanged)
  }
}

/** A batch makes “collapse all” one update. The keys describe locations, never display names. */
export function setNavigationOpen(ids: readonly string[], open: boolean): void {
  const next = { ...read() }
  for (const id of ids) next[id] = open
  snapshot = next
  try {
    window.localStorage.setItem(key, JSON.stringify(next))
    memoryOnly = false
  } catch {
    memoryOnly = true
  }
  notify()
}
export const navigationKey = (...parts: string[]) => JSON.stringify(parts)
export function useNavigationOpen(id: string, initiallyOpen = true): boolean {
  return useSyncExternalStore(
    subscribe,
    () => current()[id] ?? initiallyOpen,
    () => initiallyOpen,
  )
}
export const sessionProjectKey = (id: string) => navigationKey('session-project', id)
export const sessionBranchKey = (id: string) => navigationKey('session-parent', id)
export function useNavigationDisclosure() {
  const values = useSyncExternalStore(subscribe, current, () => empty)
  return useCallback((id: string, initiallyOpen = true) => values[id] ?? initiallyOpen, [values])
}

/** Search opens paths to matching descendants. Folds made during a search belong to that query. */
export function useNavigationSearch(saved: ReturnType<typeof useNavigationDisclosure>) {
  const [query, setText] = useState('')
  const [folded, setFolded] = useState<ReadonlySet<string>>(new Set())
  const filter = query.trim().toLocaleLowerCase()
  const setQuery = (value: string) => {
    setText(value)
    setFolded(new Set())
  }
  const expanded = useCallback(
    (id: string) => (filter ? !folded.has(id) : saved(id)),
    [filter, folded, saved],
  )
  const setExpanded = (ids: readonly string[], value: boolean) => {
    if (!filter) {
      setNavigationOpen(ids, value)
      return
    }
    setFolded((previous) => {
      const next = new Set(previous)
      for (const id of ids) {
        if (value) next.delete(id)
        else next.add(id)
      }
      return next
    })
  }
  return { query, filter, setQuery, expanded, setExpanded }
}

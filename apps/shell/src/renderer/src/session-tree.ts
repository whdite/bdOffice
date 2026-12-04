type SessionNode = { id: string; parentId?: string }
function byParent<T extends SessionNode>(sessions: readonly T[]) {
  const children = new Map<string, T[]>()
  for (const s of sessions)
    if (s.parentId) {
      const group = children.get(s.parentId) ?? []
      group.push(s)
      children.set(s.parentId, group)
    }
  return children
}
export function sessionSubtreeIds(
  sessions: readonly SessionNode[],
  root: string | null,
): Set<string> {
  const children = byParent(sessions),
    result = new Set<string>(),
    stack = root ? [root] : []
  while (stack.length) {
    const id = stack.pop()!
    if (result.has(id)) continue
    result.add(id)
    for (const child of children.get(id) ?? []) stack.push(child.id)
  }
  return result
}
/** Preserve list order and treat a missing parent as a root (filtered, imported or moved sessions). */
export function sessionTreeRows<T extends { id: string; parentId?: string }>(
  sessions: readonly T[],
  expanded: (id: string) => boolean = () => true,
  matches?: (session: T) => boolean,
): Array<{ meta: T; depth: number; hasChildren: boolean }> {
  const byId = new Map(sessions.map((s) => [s.id, s]))
  const children = byParent(sessions)
  const visible = matches ? new Set<string>() : undefined
  for (const s of sessions) {
    if (visible && matches?.(s)) {
      let ancestor: T | undefined = s
      while (ancestor && !visible.has(ancestor.id)) {
        visible.add(ancestor.id)
        ancestor = ancestor.parentId ? byId.get(ancestor.parentId) : undefined
      }
    }
  }
  const rows: Array<{ meta: T; depth: number; hasChildren: boolean }> = []
  const seen = new Set<string>()
  const stack = sessions
    .filter((s) => !s.parentId || !byId.has(s.parentId))
    .reverse()
    .map((meta) => ({ meta, depth: 0 }))
  while (stack.length) {
    const { meta, depth } = stack.pop()!
    if (seen.has(meta.id) || (visible && !visible.has(meta.id))) continue
    seen.add(meta.id)
    const items = (children.get(meta.id) ?? []).filter((s) => !visible || visible.has(s.id))
    rows.push({ meta, depth, hasChildren: items.length > 0 })
    if (expanded(meta.id)) {
      for (let i = items.length - 1; i >= 0; i--) stack.push({ meta: items[i]!, depth: depth + 1 })
    }
  }
  return rows
}

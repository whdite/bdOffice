/** One IPC subscription per renderer/session. Serialize transitions so a late
 * unsubscribe from a closed panel cannot detach a panel that just reopened. */
export function sharedSubscriptions(
  connect: (id: string) => Promise<unknown>,
  disconnect: (id: string) => Promise<unknown>,
) {
  const registrations = new Map<
    string,
    { count: number; connected: boolean; tail: Promise<void> }
  >()
  return (id: string) => {
    const entry = registrations.get(id) ?? { count: 0, connected: false, tail: Promise.resolve() }
    registrations.set(id, entry)
    const sync = () => {
      entry.tail = entry.tail
        .then(async () => {
          const wanted = entry.count > 0
          if (wanted !== entry.connected) {
            await (wanted ? connect(id) : disconnect(id))
            entry.connected = wanted
          }
        })
        .catch(() => {})
        .finally(() => {
          if (!entry.connected && !entry.count && registrations.get(id) === entry)
            registrations.delete(id)
        })
    }
    entry.count++
    sync()
    let released = false
    return () => {
      if (released) return
      released = true
      entry.count--
      sync()
    }
  }
}

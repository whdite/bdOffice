import { normalizeHistory } from './state.mjs'

// Scope all cursors to the selected session and transport generation. Older hosts
// support afterSequence and relative offsets only. File conversations have no events.
export const activeState = (state) =>
  ['queued', 'preparing', 'running', 'verifying', 'pausing', 'cancelling'].includes(state)
export function nextSyncMs(active, idleRounds, light = false) {
  if (active) return light ? 2800 : 1800
  return [3200, 5600, 10000, light ? 22000 : 12000][Math.min(3, idleRounds)]
}

export class HistoryWindow {
  constructor() {
    this.messages = []
    this.offset = 0
    this.more = false
    this.cursor = null
  }
  tail(incremental) {
    if (!incremental || this.messages.length < 2) return {}
    const anchor = this.messages.at(-2)
    return Number.isSafeInteger(anchor.index) && /^[a-f0-9]{64}$/.test(anchor.id)
      ? { anchorIndex: anchor.index, anchorId: anchor.id }
      : {}
  }
  older(incremental) {
    if (!this.more || !this.offset) return null
    // Overlap one entry to detect edits and a moving offset on older hosts.
    const first = this.messages[0]?.index
    if (incremental && Number.isSafeInteger(first)) return { beforeIndex: first + 1 }
    return { beforeOffset: Math.max(0, this.offset - 1) }
  }
  apply(page, request = {}, older = false) {
    const incoming = normalizeHistory(page?.messages)
    const previous = this.messages
    let next = incoming,
      kept = false
    if (older) {
      const overlap = incoming.findIndex((row) => row.id === previous[0]?.id)
      if (previous.length && overlap < 0) throw Error('HISTORY_MOVED')
      const prefix = overlap < 0 ? incoming : incoming.slice(0, overlap)
      if (!prefix.length && page.hasMore && previous.length) throw Error('HISTORY_MOVED')
      const existing = new Set(previous.map((row) => row.id))
      next = [...prefix.filter((row) => !existing.has(row.id)), ...previous]
    } else if (page.incremental === true) {
      const anchor = previous.findIndex(
        (row) => row.id === request.anchorId && row.index === request.anchorIndex,
      )
      if (anchor < 0 || page.startIndex !== request.anchorIndex + 1) throw Error('HISTORY_MOVED')
      next = [...previous.slice(0, anchor + 1), ...incoming]
      kept = true
    } else if (incoming.length && page.hasMore) {
      const overlap = previous.findIndex((row) => row.id === incoming[0].id)
      if (overlap > 0) {
        next = [...previous.slice(0, overlap), ...incoming]
        kept = true
      }
    }
    if (!older) this.cursor = Number.isSafeInteger(page.cursor) ? page.cursor : null
    if (!kept) this.more = !!page.hasMore
    this.offset = Number.isSafeInteger(page.nextOffset)
      ? page.nextOffset + (kept ? next.length - incoming.length : 0)
      : next.length
    const changed =
      previous.length !== next.length ||
      next.some((row, i) => row.id !== previous[i]?.id || row.text !== previous[i]?.text)
    if (changed) this.messages = next
    return changed
  }
}

export class SessionRefresh {
  constructor(id) {
    this.id = id
    this.history = new HistoryWindow()
    this.lastFull = 0
    this.lastTaskRead = 0
    this.idle = 0
    this.retryAll = true
  }
  // Even a quiet stream needs a bounded refresh for independent saves and undo.
  async plan(rpc, flags, now = Date.now()) {
    const full = { messages: true, tasks: true, results: true, full: true }
    if (
      this.retryAll ||
      now - this.lastFull >= 60000 ||
      this.history.cursor === null ||
      !flags.poll ||
      this.noEvents
    )
      return full
    const params = { sessionId: this.id, afterSequence: this.history.cursor }
    if (flags.probe) params.changesOnly = true
    let update
    try {
      update = await rpc('events.poll', params)
    } catch (error) {
      if (!['METHOD_NOT_SUPPORTED', 'INVALID_REQUEST'].includes(error?.code)) throw error
      this.noEvents = true
      return full
    }
    if (
      update?.resyncRequired ||
      !Number.isSafeInteger(update?.cursor) ||
      update.cursor < this.history.cursor ||
      !Array.isArray(update.events)
    )
      return full
    const messages = update.cursor !== this.history.cursor || update.events.length > 0
    // Never replay tool output as chat. Read an authoritative tail on every change,
    // including replacement text, truncated events, and missed streaming fragments.
    const tasks =
      typeof update.taskRevision === 'string'
        ? this.taskRevision !== update.taskRevision
        : messages || now - this.lastTaskRead >= 18000
    return { messages, tasks, results: tasks, full: false }
  }
  async read(rpc, flags, manual = false) {
    const all = { messages: true, tasks: true, results: true, full: true }
    const plan = manual ? all : await this.plan(rpc, flags)
    const sessionId = this.id
    const request = this.history.tail(flags.incremental && !plan.full && !this.noEvents)
    const values = await Promise.allSettled([
      plan.messages ? rpc('messages.history', { sessionId, ...request }) : undefined,
      plan.tasks ? rpc('tasks.list', { sessionId }) : undefined,
      plan.results ? rpc('results.list', { sessionId }) : undefined,
    ])
    this.retryAll = values.some((v) => v.status === 'rejected')
    const [history, tasks, results] = values
    if (plan.full && !this.retryAll) this.lastFull = Date.now()
    if (tasks.status === 'fulfilled' && tasks.value) {
      this.taskRevision = tasks.value.taskRevision
      this.lastTaskRead = Date.now()
    }
    const moved =
      history.status === 'fulfilled' &&
      history.value &&
      history.value.cursor !== this.history.cursor
    this.idle = moved || this.retryAll ? 0 : this.idle + 1
    return { request, history, tasks, results, plan }
  }
}

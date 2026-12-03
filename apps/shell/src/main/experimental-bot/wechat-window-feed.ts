import { createHash, randomUUID } from 'node:crypto'
import type { WechatWindowFeedStatus } from '../../shared/wechat-observations'
import type { IncomingEvent } from './store'
import type { DesktopWechatSnapshot } from './wechat-observation'

export interface WindowRow {
  kind: 'text' | 'attachment'
  text: string
  truncated: boolean
  side: 'left' | 'right' | 'unknown'
}
export interface WindowFrame {
  surface: string
  conversation: string
  method: 'uia' | 'ocr'
  atEnd?: boolean
  rows: WindowRow[]
}
interface Cursor {
  conversation: string
  method: WindowFrame['method']
  session: string
  sequence: number
  tail: string[]
  history: string[][]
  gap?: string[]
  emptyConfirmed: boolean
}
const equal = (a: string[], b: string[]) => a.length === b.length && a.every((v, i) => v === b[i])
const rowKey = (row: WindowRow) =>
  createHash('sha256')
    .update(
      JSON.stringify([
        row.kind,
        row.side,
        row.text.normalize('NFC').replace(/\s+/gu, ' ').trim(),
        row.truncated,
      ]),
    )
    .digest('hex')
const selfChat =
  /^(文件传输助手|檔案傳輸助手|文件傳輸助手|file\s*transfer(?:\s*assistant)?|filehelper)$/iu
function overlap(previous: string[], next: string[]): number {
  for (let size = Math.min(previous.length, next.length); size > 0; size--) {
    if (previous.slice(-size).every((key, i) => key === next[i])) return size
  }
  return 0
}

/** Each visible conversation starts at a baseline. A vanished window, a chat
 * switch or resuming after an authoritative bridge requires a fresh one. */
export class WechatWindowCursor {
  private readonly surfaces = new Map<string, Cursor>()
  private readonly pending: IncomingEvent[] = []
  reset() {
    this.surfaces.clear()
    this.pending.length = 0
  }
  private flush(accept: (event: IncomingEvent) => void) {
    while (this.pending.length) {
      accept(this.pending[0]!)
      this.pending.shift()
    }
  }
  update(frames: WindowFrame[], accept: (event: IncomingEvent) => void) {
    this.flush(accept)
    const present = new Set(frames.map((f) => f.surface))
    for (const key of this.surfaces.keys()) if (!present.has(key)) this.surfaces.delete(key)
    for (const frame of frames) {
      if (frame.atEnd === false) continue
      const keys = frame.rows.map(rowKey)
      const cursor = this.surfaces.get(frame.surface)
      if (!cursor || cursor.conversation !== frame.conversation || cursor.method !== frame.method) {
        this.surfaces.set(frame.surface, {
          conversation: frame.conversation,
          method: frame.method,
          tail: keys,
          history: [keys],
          session: randomUUID(),
          sequence: 0,
          emptyConfirmed: false,
        })
        continue
      }
      if (equal(cursor.tail, keys)) {
        if (!keys.length) cursor.emptyConfirmed = true
        cursor.gap = undefined
        continue
      }
      if (!keys.length) continue
      // Older viewports encountered while scrolling may reappear partially or
      // at another size. Keep the high-water mark until it reappears.
      if (
        cursor.history.some((h) =>
          h.some((_, i) => i + keys.length <= h.length && keys.every((k, j) => h[i + j] === k)),
        )
      )
        continue
      // Rejoining a previously seen tail after scrolling back can add one
      // new row while older rows are still on screen.
      let matched = overlap(cursor.tail, keys)
      for (const prior of cursor.history) {
        const size = overlap(prior, keys)
        if (size >= 2) matched = Math.max(matched, size)
      }
      if (cursor.tail.length && (!matched || (matched < cursor.tail.length && matched < 2))) {
        // If the entire view has moved beyond our anchors, two unchanged
        // samples re-establish a baseline without importing the intervening history.
        if (!cursor.gap || !equal(cursor.gap, keys)) {
          cursor.gap = keys
          continue
        }
      } else if (cursor.tail.length || cursor.emptyConfirmed) {
        for (let i = matched; i < frame.rows.length; i++) {
          const row = frame.rows[i]!
          if (row.side === 'right' && !selfChat.test(frame.conversation)) continue
          this.pending.push({
            account: '',
            chat: frame.conversation,
            conversationName: frame.conversation,
            sender: '',
            messageId: `window-${cursor.session}-${cursor.sequence + i - matched}`,
            text: row.text,
            attachments: [],
            replyTo: '',
            observedBy: frame.method,
            observationTruncated: row.truncated,
          })
        }
        cursor.sequence += keys.length - matched
      }
      cursor.tail = keys
      cursor.gap = undefined
      cursor.history.push(keys)
      if (cursor.history.length > 32) cursor.history.shift()
    }
    this.flush(accept)
  }
}

export class WechatWindowFeed {
  private readonly cursor = new WechatWindowCursor()
  private timer?: ReturnType<typeof setTimeout>
  private stopped = false
  status: WechatWindowFeedStatus = { state: 'starting', windows: 0, methods: [] }
  constructor(
    private readonly capture: () => Promise<DesktopWechatSnapshot>,
    private readonly external: () => boolean,
    private readonly accept: (event: IncomingEvent) => void,
    private readonly changed: () => void,
    private readonly interval = 4000,
  ) {}
  start() {
    if (!this.timer) this.schedule(0)
  }
  stop() {
    this.stopped = true
    clearTimeout(this.timer)
    this.cursor.reset()
  }
  private schedule(ms: number) {
    if (!this.stopped) {
      this.timer = setTimeout(() => void this.poll(), ms)
      this.timer.unref?.()
    }
  }
  private set(status: WechatWindowFeedStatus) {
    if (JSON.stringify(this.status) !== JSON.stringify(status)) {
      this.status = status
      this.changed()
    }
  }
  private useReportingBridge() {
    if (!this.external()) return false
    this.cursor.reset()
    this.set({ state: 'external', windows: 0, methods: [] })
    return true
  }
  private async poll() {
    try {
      if (this.useReportingBridge()) return
      const snapshot = await this.capture()
      if (this.stopped || this.useReportingBridge()) return
      const frames = snapshot.frames ?? []
      this.cursor.update(frames, this.accept)
      const unreadable = ['unavailable', 'render_only'].includes(snapshot.status.state)
      this.set({
        state: frames.length ? 'watching' : unreadable ? 'unavailable' : 'waiting_window',
        windows: frames.length,
        methods: [...new Set(frames.map((f) => f.method))].sort(),
      })
    } catch {
      if (!this.stopped) this.set({ state: 'unavailable', windows: 0, methods: [] })
    } finally {
      this.schedule(this.interval)
    }
  }
}

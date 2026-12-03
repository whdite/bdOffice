/** Portable Bot board projection used by the desktop and paired clients. */
export type BotChoice = 'self' | 'collaborate' | 'delegate' | 'snooze' | 'dismiss' | 'complete'
export type BotItemState = 'attention' | 'mine' | 'queued' | 'working' | 'completed' | 'dismissed'
export interface BotAttachment {
  name: string
  sourceId?: string
  sha256?: string
  ready?: boolean
  supported?: boolean
}
export interface BotItem {
  id: string
  title: string
  details: string
  source: 'local' | 'wechat'
  observedBy?: 'uia' | 'ocr'
  account: string
  conversation: string
  attachments: BotAttachment[]
  state: BotItemState
  revision: number
  updatedAt: number
  remindAt: number | null
  sessionId: string | null
  taskId: string | null
  taskState?: string
  reason?: string
}
export const BOT_LANES = ['attention', 'active', 'scheduled', 'closed'] as const
export type BotLane = (typeof BOT_LANES)[number]
export interface BotBoardQuery {
  lane?: BotLane
  source?: BotItem['source']
  search?: string
  offset?: number
  limit?: number
}
export interface BotBoardPage {
  counts: Record<BotLane, number>
  total: number
  completed: number
  dismissed: number
  items: BotItem[]
  nextOffset: number | null
}
export function botLane(item: BotItem, now = Date.now()): BotLane {
  if (item.state === 'completed' || item.state === 'dismissed') return 'closed'
  if (item.taskState === 'waiting_user' || item.reason === 'waiting_attachment') return 'attention'
  if (item.remindAt !== null && item.remindAt > now) return 'scheduled'
  if (item.state === 'attention' || item.reason === 'reminder_due') return 'attention'
  return 'active'
}
export function botChoices(item: BotItem): BotChoice[] {
  if (item.state === 'queued' && item.reason === 'waiting_attachment') return ['self', 'dismiss']
  if (['completed', 'dismissed', 'queued', 'working'].includes(item.state)) return []
  return item.state === 'mine'
    ? ['complete', 'snooze', 'dismiss']
    : ['self', 'collaborate', 'delegate', 'snooze', 'dismiss']
}
export function projectBotBoard(
  items: readonly BotItem[],
  query: BotBoardQuery = {},
  now = Date.now(),
): BotBoardPage {
  const search = query.search?.trim().toLocaleLowerCase()
  const counts: Record<BotLane, number> = { attention: 0, active: 0, scheduled: 0, closed: 0 }
  const matched: BotItem[] = []
  let completed = 0,
    dismissed = 0,
    total = 0
  for (const item of items) {
    if (query.source && query.source !== item.source) continue
    if (
      search &&
      ![
        item.title,
        item.details,
        item.conversation,
        item.account,
        ...item.attachments.map((a) => a.name),
      ].some((field) => field.toLocaleLowerCase().includes(search))
    )
      continue
    const lane = botLane(item, now)
    counts[lane]++
    total++
    if (item.state === 'completed') completed++
    if (item.state === 'dismissed') dismissed++
    if (!query.lane || query.lane === lane) matched.push(item)
  }
  const start = query.offset ?? 0,
    end = start + (query.limit ?? matched.length)
  return {
    counts,
    total,
    completed,
    dismissed,
    items: matched.slice(start, end),
    nextOffset: end < matched.length ? end : null,
  }
}
export const BOT_NOTICE_KINDS = [
  'incoming',
  'result',
  'reminder',
  'digest',
  'attention',
  'message',
  'legacy',
] as const
export type BotNoticeKind = (typeof BOT_NOTICE_KINDS)[number]
export interface BotNotice {
  id: string
  sequence: number
  kind: BotNoticeKind
  title: string
  body: string
  itemId: string | null
  createdAt: number
  dueAt: number
  read: boolean
}
export interface BotNoticePage {
  notices: BotNotice[]
  unread: number
  nextBefore: number | null
}

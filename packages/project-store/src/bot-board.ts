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
  officeRevision?: number
  waitingFor?: 'clarification' | 'approval' | 'conflict'
  question?: string
  assignment?: 'delegate' | 'collaborate'
  /** Only filenames from the current Office task revision are projected here. */
  savedFiles?: string[]
  pendingFiles?: string[]
  reason?: string
}
export const BOT_LANES = ['attention', 'active', 'scheduled', 'closed'] as const
const statusText: Record<string, [string, string]> = {
  reminder_due: ['提醒已到期', 'Reminder due'],
  waiting_attachment: [
    '等待补齐原件，收到后自动继续',
    'Waiting for files, then work resumes automatically',
  ],
  source_updated: ['材料有更新，请核对新要求', 'Review the updated brief'],
  daily_digest: ['定时汇总', 'Scheduled digest'],
  collaboration_ready: ['Bot 已完成分工，等你接手', 'Your part is next'],
  bot_handoff_failed: ['未能开始处理，可重新委托', 'Could not start. You can delegate again'],
  bot_task_removed: ['任务记录已移除', 'Office task removed'],
  bot_paused: ['Bot 已暂停', 'Bot paused'],
  result_not_verified: ['结果待核对，请查看任务会话', 'Check the result in the task chat'],
  waiting_user: ['需要你在任务会话中确认', 'Input needed in the task chat'],
  waiting_device: ['等待设备就绪', 'Waiting for device'],
  waiting_resource: ['等待文件可用，将自动继续', 'Work resumes when the file becomes available'],
  verifying: ['正在核对交付结果', 'Verifying the result'],
  pausing: ['正在暂停', 'Pausing'],
  cancelling: ['正在停止', 'Stopping'],
  bot_session_retired: [
    '原会话已关闭，可重新委托',
    'The session was closed. You can delegate again',
  ],
  bot_work_copy_changed: ['工作副本已更改，请先核对', 'Review the changed working copy'],
  bot_unsafe_work_directory: ['工作目录不可用，请检查文件夹', 'Check the working folder'],
  paused: ['已暂停，可在任务会话中继续', 'Paused. Resume in the task chat'],
  interrupted: ['任务中断，可在会话中继续', 'Interrupted. Continue in the task chat'],
  failed: ['未完成，请查看任务会话', 'Incomplete. Check the task chat'],
  cancelled: ['本次处理已停止', 'Work stopped'],
  queued: ['正在准备任务', 'Preparing task'],
  working: ['Bot 正在处理', 'Bot is working'],
}
export function botItemStatus(item: BotItem, zh = true): string {
  const label =
    statusText[item.reason ?? ''] ?? statusText[item.taskState ?? ''] ?? statusText[item.state]
  return label?.[zh ? 0 : 1] ?? ''
}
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
  if (
    item.reason === 'waiting_attachment' ||
    (item.state === 'working' &&
      ['waiting_user', 'interrupted', 'paused', 'waiting_device'].includes(item.taskState ?? ''))
  )
    return 'attention'
  if (item.remindAt !== null && item.remindAt > now) return 'scheduled'
  if (item.state === 'attention' || item.reason === 'reminder_due') return 'attention'
  return 'active'
}
export function botChoices(item: BotItem): BotChoice[] {
  if (item.state === 'queued' && item.reason === 'waiting_attachment') return ['self', 'dismiss']
  if (['completed', 'dismissed', 'queued', 'working'].includes(item.state)) return []
  return item.state === 'mine'
    ? ['complete', 'collaborate', 'delegate', 'snooze', 'dismiss']
    : ['self', 'collaborate', 'delegate', 'snooze', 'complete', 'dismiss']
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

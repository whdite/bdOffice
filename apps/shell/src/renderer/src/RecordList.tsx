import { useState } from 'react'
import {
  ArrowUpRight16Regular,
  Chat16Regular,
  CheckmarkCircle16Regular,
  Checkmark16Regular,
  CheckmarkCircle20Regular,
  Clock16Regular,
  Dismiss16Regular,
  DocumentCheckmark16Regular,
  History20Regular,
  PauseCircle16Regular,
  Search16Regular,
  Warning16Regular,
} from '@fluentui/react-icons'
import { officeTaskCopy, PortableOfficeResults } from '@genoffice/ui'
import type { PortableResultRecord } from '@genoffice/project-store'
import type { AssistantTaskView } from '../../shared/assistant-task-api'

function activityTime(at: number, lang: string) {
  const date = new Date(at)
  const today = new Date()
  return date.toLocaleString(
    lang,
    date.toDateString() === today.toDateString()
      ? { hour: '2-digit', minute: '2-digit' }
      : {
          month: 'short',
          day: 'numeric',
          ...(date.getFullYear() !== today.getFullYear() ? { year: 'numeric' as const } : {}),
        },
  )
}

export function RecordList({
  tasks,
  lang,
  unreadCount,
  unread,
  attention,
  working,
  results,
  onOpen,
  onRead,
  onAllRead,
  onResults,
}: {
  tasks: AssistantTaskView[]
  lang: string
  unreadCount: number
  unread: Set<string>
  attention: (task: AssistantTaskView) => boolean
  working: boolean
  results: { taskId: string; records: PortableResultRecord[] } | null
  onOpen: (task: AssistantTaskView) => void
  onRead: (task: AssistantTaskView) => void
  onAllRead: () => void
  onResults: (task: AssistantTaskView) => void
}) {
  const zh = lang.startsWith('zh')
  const t = (cn: string, en: string) => (zh ? cn : en)
  const copy = officeTaskCopy(lang)
  const [query, setQuery] = useState('')
  const [onlyUnread, setOnlyUnread] = useState(false)
  const [limit, setLimit] = useState(30)
  const filter = query.trim().toLocaleLowerCase()
  const filtered = onlyUnread && unreadCount > 0
  const groups = [
    t('待处理', 'Needs attention'),
    t('进行中', 'In progress'),
    t('未读更新', 'Unread'),
    t('今天', 'Today'),
    t('昨天', 'Yesterday'),
    t('更早', 'Earlier'),
  ]
  const today = new Date()
  today.setHours(0, 0, 0, 0)
  const yesterday = new Date(today)
  yesterday.setDate(yesterday.getDate() - 1)
  const bucket = (task: AssistantTaskView) => {
    if (attention(task) || task.state === 'paused') return 0
    if (!['completed', 'failed', 'cancelled'].includes(task.state)) return 1
    if (unread.has(task.id)) return 2
    return task.updatedAt >= today.getTime() ? 3 : task.updatedAt >= yesterday.getTime() ? 4 : 5
  }
  const rows = tasks
    .filter(
      (task) =>
        (!filtered || unread.has(task.id)) &&
        (!filter ||
          [task.title, copy.status(task.state), copy.reason(task.reason, task.budget)]
            .filter(Boolean)
            .join(' ')
            .toLocaleLowerCase()
            .includes(filter)),
    )
    .map((task) => ({ task, group: bucket(task) }))
    .sort((a, b) => a.group - b.group || b.task.updatedAt - a.task.updatedAt)
  const clear = () => {
    setQuery('')
    setOnlyUnread(false)
    setLimit(30)
  }
  return (
    <>
      <div className="ai-record-tools">
        <label className="ai-record-search">
          <Search16Regular aria-hidden="true" />
          <input
            type="search"
            value={query}
            aria-label={t('搜索工作记录', 'Search work records')}
            placeholder={t('搜索任务', 'Search tasks')}
            onChange={(e) => {
              setQuery(e.currentTarget.value)
              setLimit(30)
            }}
            onKeyDown={(e) => {
              if (e.key === 'Escape' && query && !e.nativeEvent.isComposing) {
                e.preventDefault()
                e.stopPropagation()
                setQuery('')
              }
            }}
          />
          {query && (
            <button
              type="button"
              onClick={() => setQuery('')}
              aria-label={t('清除搜索', 'Clear search')}
            >
              <Dismiss16Regular />
            </button>
          )}
        </label>
        {unreadCount > 0 && (
          <div className="ai-record-readbar">
            <button
              type="button"
              aria-pressed={filtered}
              onClick={() => {
                setOnlyUnread(!filtered)
                setLimit(30)
              }}
              title={t('只看未读', 'Show unread only')}
            >
              <i aria-hidden="true" />
              {zh ? unreadCount + ' 条未读' : unreadCount + ' unread'}
            </button>
            <button
              type="button"
              disabled={working}
              onClick={() => {
                setOnlyUnread(false)
                onAllRead()
              }}
              aria-label={t('全部标为已读', 'Mark all as read')}
              title={t('全部标为已读', 'Mark all as read')}
            >
              <CheckmarkCircle16Regular aria-hidden="true" />
              <span>{t('全部已读', 'Mark all read')}</span>
            </button>
          </div>
        )}
      </div>
      <div className="ai-record-scroll">
        {!rows.length && (
          <div className="ai-record-empty">
            <History20Regular aria-hidden="true" />
            <p>
              {tasks.length
                ? t('没有匹配的任务', 'No matching tasks')
                : t('还没有工作记录', 'No work records yet')}
            </p>
            {tasks.length > 0 && (
              <button type="button" onClick={clear}>
                {t('清除筛选', 'Clear filters')}
              </button>
            )}
          </div>
        )}
        {rows.slice(0, limit).map(({ task, group }, index) => {
          const isUnread = unread.has(task.id)
          const label =
            task.confirmation?.kind === 'clarification'
              ? t('等待回复', 'Reply needed')
              : copy.status(task.state)
          const reason = copy.reason(task.reason, task.budget)
          const kind =
            group === 0
              ? 'attention'
              : group === 1
                ? 'progress'
                : task.state === 'completed'
                  ? 'success'
                  : task.state === 'failed'
                    ? 'failed'
                    : 'quiet'
          const Icon = task.confirmation
            ? Chat16Regular
            : task.state === 'paused'
              ? PauseCircle16Regular
              : kind === 'attention' || kind === 'failed'
                ? Warning16Regular
                : kind === 'success'
                  ? CheckmarkCircle20Regular
                  : Clock16Regular
          const expanded = results?.taskId === task.id
          const heading = rows[index - 1]?.group !== group
          return (
            <div key={task.id}>
              {heading && <h4 className="ai-record-heading">{groups[group]}</h4>}
              <article
                className="activity-record-row"
                data-task-state={task.state}
                data-kind={kind}
                data-unread={isUnread}
              >
                <div className="ai-record-main">
                  <button
                    type="button"
                    className="ai-record-open"
                    onClick={() => onOpen(task)}
                    title={task.title}
                    aria-label={t('查看对话', 'Open conversation') + ' · ' + task.title}
                  >
                    <span className="ai-record-icon">
                      <Icon aria-hidden="true" />
                    </span>
                    <span className="ai-record-caption">
                      <strong>{task.title}</strong>
                      <span className="ai-record-meta">
                        <span>{label}</span>
                        <time dateTime={new Date(task.updatedAt).toISOString()}>
                          {activityTime(task.updatedAt, lang)}
                        </time>
                      </span>
                    </span>
                    {!isUnread && (
                      <ArrowUpRight16Regular className="ai-record-arrow" aria-hidden="true" />
                    )}
                  </button>
                  {isUnread && (
                    <button
                      type="button"
                      className="ai-record-mark"
                      disabled={working}
                      onClick={() => onRead(task)}
                      title={t('标为已读', 'Mark as read')}
                      aria-label={t('标为已读', 'Mark as read') + ' · ' + task.title}
                    >
                      <Checkmark16Regular aria-hidden="true" />
                    </button>
                  )}
                </div>
                {reason && <p className="ai-record-reason">{reason}</p>}
                {task.evidenceIds.length > 0 && (
                  <div className="ai-record-actions">
                    <button type="button" aria-expanded={expanded} onClick={() => onResults(task)}>
                      <DocumentCheckmark16Regular aria-hidden="true" />
                      {expanded ? t('收起成果', 'Hide results') : t('查看成果', 'View results')}
                    </button>
                  </div>
                )}
                {expanded && <PortableOfficeResults records={results.records} lang={lang} />}
              </article>
            </div>
          )
        })}
        {rows.length > limit && (
          <button className="ai-record-more" type="button" onClick={() => setLimit((n) => n + 30)}>
            {t('显示更多任务', 'Show more tasks')}
          </button>
        )}
      </div>
    </>
  )
}

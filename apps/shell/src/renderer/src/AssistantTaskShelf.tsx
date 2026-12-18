import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { TaskResolution } from '@genoffice/agent-core'
import { ArrowClockwise16Regular, Chat16Regular, Warning16Regular } from '@fluentui/react-icons'
import { activityTime } from './ActivityPanel'
import { officeTaskCopy, PortableOfficeResults, TaskQuestionReply } from '@genoffice/ui'
import type { PortableResultRecord } from '@genoffice/project-store'
import type {
  AssistantTaskControl,
  AssistantTaskFeed,
  AssistantTasksApi,
  AssistantTaskView,
} from '../../shared/assistant-task-api'

declare global {
  interface Window {
    aiOfficeTasks?: AssistantTasksApi
  }
}

export interface TaskActivity {
  running: number
  waiting: number
  attention: number
  total: number
  unread: number
  latest?: number
}

export function AssistantTaskShelf({
  lang,
  embedded = false,
  visible = true,
  onActivityChange,
  onNavigate,
  sessionId,
  onOpenFile,
  onLayout,
  onComposeReply,
  activeVerdict,
}: {
  lang: string
  sessionId?: string
  onOpenFile?(path: string): void
  onLayout?(): void
  onComposeReply?(): void
  activeVerdict?: TaskResolution
  embedded?: boolean
  visible?: boolean
  onActivityChange?(activity: TaskActivity): void
  onNavigate?(): void
}) {
  const api = window.aiOfficeTasks,
    copy = officeTaskCopy(lang)
  const [open, setOpen] = useState(false),
    [feed, setFeed] = useState<AssistantTaskFeed>({ tasks: [], notices: [], throughCursor: 0 })
  const expanded = !!sessionId || (embedded ? visible : open)
  const [loaded, setLoaded] = useState(false),
    [feedError, setFeedError] = useState(false)
  const [limit, setLimit] = useState(30)
  const feedVersion = useRef(0)
  const controlLock = useRef(false)
  const [showOlder, setShowOlder] = useState(false)
  const previousNotices = useRef<Set<string> | undefined>(undefined)
  const noticeSequence = useRef(0)
  const [working, setWorking] = useState(''),
    [error, setError] = useState('')
  useLayoutEffect(() => {
    onLayout?.()
  }, [feed.throughCursor, onLayout, error])
  const [results, setResults] = useState<{
    taskId: string
    records: PortableResultRecord[]
  } | null>(null)
  useEffect(() => {
    if (!api) return
    let alive = true,
      pending = false
    const poll = async () => {
      if (pending || document.visibilityState === 'hidden') return
      pending = true
      const version = feedVersion.current
      try {
        const value = await api.feed(sessionId)
        if (alive && version === feedVersion.current) {
          setFeed(value)
          setLoaded(true)
          setFeedError(false)
        }
      } catch {
        if (alive) setFeedError(true)
      } finally {
        pending = false
      }
    }
    void poll()
    const timer = setInterval(() => void poll(), expanded ? 700 : 2_000)
    document.addEventListener('visibilitychange', poll)
    window.addEventListener('focus', poll)
    return () => {
      alive = false
      clearInterval(timer)
      document.removeEventListener('visibilitychange', poll)
      window.removeEventListener('focus', poll)
    }
  }, [api, expanded, sessionId])
  const needsAttention = (task: AssistantTaskView) =>
    task.state === 'waiting_user' ||
    task.state === 'interrupted' ||
    ['outcome_unknown', 'task_context_changed', 'task_unsaved_context_unavailable'].includes(
      task.reason ?? '',
    ) ||
    (task.state === 'failed' && feed.notices.some((notice) => notice.taskId === task.id))
  const running = feed.tasks.filter((task) =>
    ['preparing', 'running', 'verifying', 'pausing', 'cancelling'].includes(task.state),
  ).length
  const waiting = feed.tasks.filter((task) =>
    ['queued', 'waiting_resource', 'waiting_device'].includes(task.state),
  ).length
  const attention = feed.tasks.filter(needsAttention).length
  const unreadCount = feed.noticeSummary?.unread ?? feed.notices.length
  useEffect(() => {
    if (!onActivityChange || !loaded) return
    const ids = new Set(feed.notices.map((n) => n.id))
    const previous = previousNotices.current
    if (previous && [...ids].some((id) => !previous.has(id))) {
      noticeSequence.current++
    }
    previousNotices.current = ids
    onActivityChange({
      running,
      waiting,
      attention,
      total: feed.tasks.length,
      unread: unreadCount,
      latest: feed.noticeSummary?.latest ?? noticeSequence.current,
    })
  }, [
    running,
    waiting,
    attention,
    feed.tasks.length,
    feed.notices,
    feed.noticeSummary?.latest,
    unreadCount,
    loaded,
    onActivityChange,
  ])
  async function markRead(ids: string[]) {
    if (!api || !ids.length) return
    setError('')
    const replies = await Promise.allSettled(ids.map((id) => api.acknowledge(id)))
    const acknowledged = new Set(ids.filter((_, index) => replies[index].status === 'fulfilled'))
    feedVersion.current++
    setFeed((current) => {
      const notices = current.notices.filter((n) => !acknowledged.has(n.id))
      const removed = current.notices.length - notices.length
      return {
        ...current,
        notices,
        ...(current.noticeSummary && {
          noticeSummary: {
            ...current.noticeSummary,
            unread: Math.max(0, current.noticeSummary.unread - removed),
          },
        }),
      }
    })
    if (acknowledged.size !== ids.length) setError(copy.unavailable)
  }
  async function markAllRead() {
    if (!api) return
    setWorking('acknowledging')
    setError('')
    try {
      if (api.acknowledgeThrough && feed.noticeSummary) {
        const updated = await api.acknowledgeThrough(feed.throughCursor, sessionId)
        feedVersion.current++
        setFeed(updated)
      } else {
        await markRead(feed.notices.map((notice) => notice.id))
      }
    } catch {
      setError(copy.unavailable)
    } finally {
      setWorking('')
    }
  }
  const run = async (task: AssistantTaskView, action: AssistantTaskControl['action']) => {
    if (!api || working || controlLock.current) return
    controlLock.current = true
    setWorking(task.id)
    setError('')
    try {
      const result = await api.control({
        taskId: task.id,
        requestId: crypto.randomUUID(),
        expectedRevision: task.revision,
        action,
        reviewed: action === 'reconcile',
        ...(action === 'reconcile' ? { continueAfterReview: true } : {}),
      })
      feedVersion.current++
      setFeed((current) => ({
        ...current,
        tasks: current.tasks.map((value) => (value.id === result.id ? result : value)),
      }))
    } catch (error) {
      setError(
        copy.reason(error instanceof Error ? error.message.split(/[: ]/).at(-1) : undefined) ??
          copy.unavailable,
      )
    } finally {
      controlLock.current = false
      setWorking('')
    }
  }
  if (!api) return embedded && visible ? <p role="alert">{copy.unavailable}</p> : null
  if (sessionId) {
    const chinese = lang.startsWith('zh')
    const tasks = feed.tasks.filter(
      (task) =>
        task.sessionId === sessionId &&
        (task.reviewTargets ||
          ['paused', 'interrupted', 'failed'].includes(task.state) ||
          task.confirmation?.kind === 'clarification'),
    )
    const immediate = tasks.filter(
      (task) => task.id === activeVerdict?.taskId || task.state !== 'failed',
    )
    const earlier = tasks.filter((task) => !immediate.includes(task))
    const show = showOlder ? [...immediate, ...earlier] : immediate
    return (
      <>
        {earlier.length > 0 && (
          <button
            type="button"
            className="agent-older-actions"
            aria-expanded={showOlder}
            onClick={() => setShowOlder(!showOlder)}
          >
            {showOlder
              ? chinese
                ? '收起先前记录'
                : 'Hide earlier tasks'
              : (chinese ? '先前需要处理的任务' : 'Earlier tasks needing attention') +
                ' · ' +
                earlier.length}
          </button>
        )}
        {show.slice(0, 8).map((task) => (
          <section
            className="office-task-item agent-task-action"
            data-task-state={task.state}
            key={task.id}
          >
            <div className="agent-task-action-icon" aria-hidden="true">
              {task.confirmation?.kind === 'clarification' ? (
                <Chat16Regular />
              ) : (
                <Warning16Regular />
              )}
            </div>
            <div className="agent-task-action-body">
              <strong>
                {task.confirmation?.kind === 'clarification'
                  ? chinese
                    ? '等待回复'
                    : 'Reply needed'
                  : copy.status(task.state)}
              </strong>
              <span title={task.title}>{task.title}</span>
              {task.reason && <p>{copy.reason(task.reason, task.budget) ?? copy.unavailable}</p>}
              {task.reviewTargets?.map((path) => (
                <p key={path}>
                  {onOpenFile ? (
                    <button type="button" onClick={() => onOpenFile(path)}>
                      {path}
                    </button>
                  ) : (
                    path
                  )}
                </p>
              ))}
              {task.steps
                .filter((step) => step.state === 'awaiting_reconciliation')
                .map((step) => (
                  <code key={step.id}>{step.label}</code>
                ))}
            </div>
            {task.confirmation?.kind === 'clarification' ? (
              onComposeReply ? (
                <button type="button" onClick={onComposeReply}>
                  {chinese ? '去回复' : 'Reply'}
                </button>
              ) : (
                <TaskQuestionReply
                  question={task.confirmation.text}
                  lang={lang}
                  answer={async (answer) => {
                    await api.answer({
                      taskId: task.id,
                      confirmationId: task.confirmation!.id,
                      expectedRevision: task.revision,
                      requestId: crypto.randomUUID(),
                      answer,
                    })
                  }}
                />
              )
            ) : (
              <button
                type="button"
                disabled={!!working}
                onClick={() =>
                  void run(
                    task,
                    task.reviewTargets ? 'reconcile' : task.state === 'failed' ? 'retry' : 'resume',
                  )
                }
              >
                {task.state === 'failed' && !task.reviewTargets && (
                  <ArrowClockwise16Regular aria-hidden="true" />
                )}
                {working === task.id
                  ? chinese
                    ? '处理中…'
                    : 'Working…'
                  : task.reviewTargets
                    ? task.pendingControl === 'cancel'
                      ? copy.acknowledge
                      : copy.reconcile
                    : task.state === 'failed'
                      ? copy.retry
                      : copy.resume}
              </button>
            )}
          </section>
        ))}
        {error && <p role="alert">{error}</p>}
        {feedError && <p role="alert">{copy.unavailable}</p>}
      </>
    )
  }
  const actionable = feed.tasks.filter(
    (task) => !['completed', 'failed', 'cancelled'].includes(task.state),
  ).length
  const zh = lang.startsWith('zh')
  const unreadTasks = new Set(feed.notices.map((notice) => notice.taskId))
  const priority = (task: AssistantTaskView) =>
    needsAttention(task)
      ? 0
      : unreadTasks.has(task.id)
        ? 1
        : !['completed', 'failed', 'cancelled'].includes(task.state)
          ? 2
          : 3
  const content = expanded ? (
    <div>
      {unreadCount > 0 && (
        <div className="activity-list-tools">
          <span>{zh ? `${unreadCount} 条未读更新` : `${unreadCount} unread updates`}</span>
          <button type="button" disabled={!!working} onClick={() => void markAllRead()}>
            {lang.startsWith('zh') ? '全部标为已读' : 'Mark all as read'}
          </button>
        </div>
      )}
      {feedError && <p role="alert">{copy.unavailable}</p>}
      {!loaded && !feedError && (
        <p role="status">{lang.startsWith('zh') ? '正在读取任务…' : 'Loading tasks…'}</p>
      )}
      {loaded && !feedError && !feed.tasks.length && (
        <p className="activity-empty">{zh ? '还没有任务记录。' : 'No tasks yet.'}</p>
      )}
      {[...feed.tasks]
        .sort((a, b) => priority(a) - priority(b) || b.updatedAt - a.updatedAt)
        .slice(0, limit)
        .map((task) => (
          <div
            key={task.id}
            className="office-task-item activity-record-row"
            data-task-state={task.state}
            data-unread={unreadTasks.has(task.id)}
          >
            <div className="activity-row-head">
              <strong>{task.title}</strong>
              <time dateTime={new Date(task.updatedAt).toISOString()}>
                {activityTime(task.updatedAt, lang)}
              </time>
            </div>
            <div className="activity-row-meta">
              <span className="activity-state" data-attention={needsAttention(task)}>
                {copy.status(task.state)}
              </span>
              {unreadTasks.has(task.id) && (
                <span className="activity-unread-label">{zh ? '未读更新' : 'Unread update'}</span>
              )}
            </div>
            {copy.reason(task.reason) && <p>{copy.reason(task.reason, task.budget)}</p>}
            {task.confirmation && <p>{copy.status('waiting_user')}</p>}
            <div className="office-task-actions">
              <button
                type="button"
                onClick={() =>
                  void api
                    .openSession(task.id)
                    .then(() => {
                      void markRead(
                        feed.notices.filter((n) => n.taskId === task.id).map((n) => n.id),
                      )
                      onNavigate?.()
                    })
                    .catch(() => setError(copy.unavailable))
                }
              >
                {lang.startsWith('zh') ? '查看对话' : 'Open conversation'}
              </button>
              {task.evidenceIds.length > 0 && (
                <button
                  type="button"
                  onClick={() =>
                    void api
                      .evidence(task.id)
                      .then((records) => setResults({ taskId: task.id, records }))
                      .catch(() => setError(copy.unavailable))
                  }
                >
                  {lang.startsWith('zh') ? '查看成果' : 'View results'}
                </button>
              )}
              {unreadTasks.has(task.id) && (
                <button
                  type="button"
                  onClick={() => {
                    void markRead(feed.notices.filter((n) => n.taskId === task.id).map((n) => n.id))
                  }}
                >
                  {zh ? '标为已读' : 'Mark as read'}
                </button>
              )}
            </div>
            {results?.taskId === task.id && (
              <PortableOfficeResults records={results.records} lang={lang} />
            )}
          </div>
        ))}
      {feed.tasks.length > limit && (
        <button type="button" onClick={() => setLimit(limit + 30)}>
          {zh ? '显示更多任务' : 'Show more tasks'}
        </button>
      )}
      {error && <p role="alert">{error}</p>}
    </div>
  ) : null
  if (embedded)
    return (
      <section
        className="office-task-panel assistant-task-records"
        aria-label={lang.startsWith('zh') ? '所有对话的任务' : 'Tasks across conversations'}
      >
        {content}
      </section>
    )
  if (!feed.tasks.length && !open) return null
  return (
    <details
      className="office-task-panel assistant-task-shelf"
      onToggle={(event) => setOpen(event.currentTarget.open)}
    >
      <summary>
        {copy.localTasks}
        {actionable ? ` · ${actionable}` : ''}
        {feed.notices.length ? ` · ${copy.notice}` : ''}
      </summary>
      {content}
    </details>
  )
}

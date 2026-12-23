import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { TaskResolution } from '@genoffice/agent-core'
import { ArrowClockwise16Regular, Chat16Regular, Warning16Regular } from '@fluentui/react-icons'
import { RecordList } from './RecordList'
import { officeTaskCopy, TaskQuestionReply } from '@genoffice/ui'
import type { PortableResultRecord } from '@genoffice/project-store'
import type {
  AssistantTaskControl,
  AssistantTaskFeed,
  AssistantTasksApi,
  AssistantTaskView,
  WorkRecordAction,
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
  visible?: boolean
  onActivityChange?(activity: TaskActivity): void
  onNavigate?(): void
}) {
  const api = window.aiOfficeTasks,
    copy = officeTaskCopy(lang)
  const [feed, setFeed] = useState<AssistantTaskFeed>({ tasks: [], notices: [], throughCursor: 0 })
  const expanded = !!sessionId || visible
  const [loaded, setLoaded] = useState(false),
    [feedError, setFeedError] = useState(false)
  const evidenceVersion = useRef(0)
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
  const [deleted, setDeleted] = useState<{ id: string; through: number } | null>(null)
  useEffect(() => {
    if (!deleted) return
    const timer = window.setTimeout(() => setDeleted(null), 6000)
    return () => window.clearTimeout(timer)
  }, [deleted])
  const unreadTasks = new Set(feed.unreadTaskIds ?? feed.notices.map((notice) => notice.taskId))
  const needsAttention = (task: AssistantTaskView) =>
    task.state === 'waiting_user' ||
    task.state === 'interrupted' ||
    task.state === 'paused' ||
    ['outcome_unknown', 'task_context_changed', 'task_unsaved_context_unavailable'].includes(
      task.reason ?? '',
    ) ||
    (task.state === 'failed' && unreadTasks.has(task.id))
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
  // Fallback for older hosts without bulk acknowledgement.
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
  if (!api) return !sessionId && visible ? <p role="alert">{copy.unavailable}</p> : null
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
  const zh = lang.startsWith('zh')
  const updateRecord = async (id: string, action: WorkRecordAction, through: number) => {
    if (controlLock.current || working) return
    controlLock.current = true
    setWorking(id)
    setError('')
    try {
      const updated = await api.updateRecord(id, action, through)
      // Ignore any earlier poll that returns after this mutation.
      feedVersion.current++
      setFeed(updated)
      setFeedError(false)
      if (action === 'delete') {
        evidenceVersion.current++
        setResults((current) => (current?.taskId === id ? null : current))
        setDeleted({ id, through })
      } else if (action === 'restore') {
        setDeleted(null)
      }
    } catch (cause) {
      setError(
        cause instanceof Error && cause.message.includes('work_record_updated')
          ? zh
            ? '这条记录有新消息，请查看后再删除。'
            : 'This record has new updates. Review them before deleting.'
          : copy.unavailable,
      )
    } finally {
      controlLock.current = false
      setWorking('')
    }
  }
  const read = (task: AssistantTaskView, through: number) => {
    if (unreadTasks.has(task.id)) void updateRecord(task.id, 'read', through)
  }
  const content = expanded ? (
    <>
      {feedError && <p role="alert">{copy.unavailable}</p>}
      {deleted && !feed.tasks.some((task) => task.id === deleted.id) && (
        <div className="ai-record-undo" role="status">
          <span>{zh ? '已删除工作记录' : 'Work record deleted'}</span>
          <button
            type="button"
            disabled={!!working}
            onClick={() => void updateRecord(deleted.id, 'restore', deleted.through)}
          >
            {zh ? '撤销' : 'Undo'}
          </button>
        </div>
      )}
      {!loaded && !feedError && <p role="status">{zh ? '正在读取任务…' : 'Loading tasks…'}</p>}
      {error && <p role="alert">{error}</p>}
      {loaded && (
        <RecordList
          tasks={feed.tasks}
          lang={lang}
          unread={unreadTasks}
          unreadCount={unreadCount}
          attention={needsAttention}
          working={!!working}
          results={results}
          throughCursor={feed.throughCursor}
          onRead={read}
          onDelete={(task, through) => void updateRecord(task.id, 'delete', through)}
          onAllRead={() => void markAllRead()}
          onOpen={(task) =>
            void api
              .openSession(task.id)
              .then(() => {
                read(task, feed.throughCursor)
                onNavigate?.()
              })
              .catch(() => setError(copy.unavailable))
          }
          onResults={(task) => {
            const version = ++evidenceVersion.current
            setResults(null)
            if (results?.taskId === task.id) return
            setError('')
            void api
              .evidence(task.id)
              .then((records) => {
                if (evidenceVersion.current === version) setResults({ taskId: task.id, records })
              })
              .catch(() => {
                if (evidenceVersion.current === version) setError(copy.unavailable)
              })
          }}
        />
      )}
    </>
  ) : null
  return (
    <section
      className="office-task-panel assistant-task-records"
      aria-label={lang.startsWith('zh') ? '所有对话的任务' : 'Tasks across conversations'}
    >
      {content}
    </section>
  )
}

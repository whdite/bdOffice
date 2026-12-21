import { useCallback, useEffect, useRef, useState } from 'react'
import { AssistantTaskShelf, type TaskActivity } from './AssistantTaskShelf'
import { RunEvidenceHistory } from './RunReviewCard'
import './workspace-records.css'

const empty: TaskActivity = { running: 0, waiting: 0, attention: 0, total: 0, unread: 0 }

/** One feed supplies the sidebar tab and the collapsed sidebar button. */
export function useRecordActivity(visible: boolean) {
  const [activity, set] = useState(empty)
  const [announce, setAnnounce] = useState(false)
  const previous = useRef<number | undefined>(undefined)
  const update = useCallback((next: TaskActivity) => {
    set((old) =>
      old.unread === next.unread &&
      old.total === next.total &&
      old.latest === next.latest &&
      old.attention === next.attention &&
      old.waiting === next.waiting &&
      old.running === next.running
        ? old
        : next,
    )
  }, [])
  useEffect(() => {
    const latest = activity.latest
    if (latest === undefined) return
    const last = previous.current
    previous.current = Math.max(latest, last ?? latest)
    if (visible || !activity.unread) setAnnounce(false)
    else if (last !== undefined && latest > last && !document.hidden) setAnnounce(true)
  }, [activity.latest, activity.unread, visible])
  useEffect(() => {
    if (!announce) return
    const timer = setTimeout(() => setAnnounce(false), 5500)
    return () => clearTimeout(timer)
  }, [announce, activity.latest])
  return { activity, update, announce }
}

export function recordDescription(activity: TaskActivity, zh: boolean) {
  const { unread, attention, running, waiting } = activity
  return [
    zh ? '工作记录' : 'Work records',
    unread ? (zh ? unread + ' 条更新' : unread + ' unread updates') : '',
    attention ? (zh ? attention + ' 项待处理' : attention + ' need attention') : '',
    running ? (zh ? running + ' 项进行中' : running + ' running') : '',
    waiting ? (zh ? waiting + ' 项等待中' : waiting + ' waiting') : '',
  ]
    .filter(Boolean)
    .join(' · ')
}

export function RecordBadge({ activity }: { activity: TaskActivity }) {
  const { unread, attention, running, waiting } = activity
  if (unread)
    return (
      <span aria-hidden="true" className="ai-record-badge">
        {unread > 99 ? '99+' : unread}
      </span>
    )
  if (attention || running || waiting)
    return <span aria-hidden="true" className="ai-record-signal" data-attention={!!attention} />
  return null
}

export function ConversationRecords({
  lang,
  sessionId,
  revision,
  undoingRunId,
  onUndo,
  onOpen,
  onWordReview,
  visible,
  onNavigate,
  onActivityChange,
  panelId,
  requestTasks,
}: {
  lang: string
  sessionId: string | null
  revision: string
  undoingRunId: string | null
  onUndo(runId: string): void
  onOpen(path: string, artifactId?: string): void
  onWordReview?(runId: string, path: string): void
  visible: boolean
  panelId: string
  requestTasks: number
  onNavigate(): void
  onActivityChange(activity: TaskActivity): void
}) {
  const zh = lang.startsWith('zh')
  const [results, setResults] = useState(false)
  useEffect(() => setResults(false), [requestTasks])
  const showResults = results && !!sessionId
  return (
    <section
      className="ai-nav-section ai-nav-records"
      id={panelId}
      role="tabpanel"
      hidden={!visible}
      aria-label={zh ? '工作记录' : 'Work records'}
    >
      <nav className="ai-record-views" aria-label={zh ? '记录类型' : 'Record type'}>
        <button type="button" aria-pressed={!showResults} onClick={() => setResults(false)}>
          {zh ? '所有任务' : 'All tasks'}
        </button>
        <button
          type="button"
          aria-pressed={showResults}
          disabled={!sessionId}
          onClick={() => setResults(true)}
        >
          {zh ? '本会话成果' : 'Chat results'}
        </button>
      </nav>
      <div className="ai-record-body" hidden={showResults}>
        <AssistantTaskShelf
          lang={lang}
          visible={visible && !showResults}
          onActivityChange={onActivityChange}
          onNavigate={onNavigate}
        />
      </div>
      {sessionId && visible && showResults && (
        <div className="ai-record-body ai-record-results">
          <RunEvidenceHistory
            key={sessionId}
            sessionId={sessionId}
            lang={lang}
            expanded
            revision={revision}
            undoingRunId={undoingRunId}
            onUndo={onUndo}
            onWordReview={
              onWordReview &&
              ((runId, path) => {
                onNavigate()
                onWordReview(runId, path)
              })
            }
            onOpen={(path, artifactId) => {
              onNavigate()
              onOpen(path, artifactId)
            }}
          />
        </div>
      )}
    </section>
  )
}

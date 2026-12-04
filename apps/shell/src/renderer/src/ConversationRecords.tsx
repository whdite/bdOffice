import { useState } from 'react'
import { ActivityPanel } from './ActivityPanel'
import { AssistantTaskShelf, type TaskActivity } from './AssistantTaskShelf'
import { RunEvidenceHistory } from './RunReviewCard'

export function ConversationRecords({
  lang,
  sessionId,
  revision,
  undoingRunId,
  onUndo,
  onOpen,
  onWordReview,
}: {
  lang: string
  sessionId: string | null
  revision: string
  undoingRunId: string | null
  onUndo(runId: string): void
  onOpen(path: string, artifactId?: string): void
  onWordReview?(runId: string, path: string): void
}) {
  const zh = lang.startsWith('zh')
  const [open, setOpen] = useState(false)
  const [tab, setTab] = useState<'tasks' | 'results'>('tasks')
  const [activity, setActivity] = useState<TaskActivity>({
    running: 0,
    waiting: 0,
    attention: 0,
    total: 0,
    unread: 0,
  })
  const status = activity.attention
    ? `${activity.attention} ${zh ? '待处理' : 'need attention'}`
    : activity.running
      ? `${activity.running} ${zh ? '进行中' : 'running'}`
      : activity.waiting
        ? `${activity.waiting} ${zh ? '等待中' : 'waiting'}`
        : ''
  const showResults = tab === 'results' && !!sessionId
  const close = () => setOpen(false)
  return (
    <ActivityPanel
      kind="records"
      lang={lang}
      title={zh ? '工作记录' : 'Work records'}
      open={open}
      setOpen={(value) => {
        if (value && activity.unread) setTab('tasks')
        setOpen(value)
      }}
      status={status}
      attention={!!activity.attention}
      unread={activity.unread}
      latest={activity.latest}
      navigation={
        <nav aria-label={zh ? '记录类型' : 'Record type'}>
          <button type="button" aria-pressed={!showResults} onClick={() => setTab('tasks')}>
            {zh ? '所有任务' : 'All tasks'}
            {activity.total > 0 && <span className="activity-nav-count">{activity.total}</span>}
          </button>
          <button
            type="button"
            aria-pressed={showResults}
            disabled={!sessionId}
            onClick={() => setTab('results')}
          >
            {zh ? '本会话成果' : 'Conversation results'}
          </button>
        </nav>
      }
    >
      <div hidden={showResults}>
        <AssistantTaskShelf
          lang={lang}
          embedded
          visible={open && !showResults}
          onActivityChange={setActivity}
          onNavigate={close}
        />
      </div>
      {sessionId && (
        <div hidden={!showResults}>
          <RunEvidenceHistory
            key={sessionId}
            sessionId={sessionId}
            lang={lang}
            expanded={open && showResults}
            revision={revision}
            undoingRunId={undoingRunId}
            onUndo={onUndo}
            onWordReview={
              onWordReview &&
              ((runId, path) => {
                close()
                onWordReview(runId, path)
              })
            }
            onOpen={(path, artifactId) => {
              close()
              onOpen(path, artifactId)
            }}
          />
        </div>
      )}
    </ActivityPanel>
  )
}

import type { AgentRunOptions } from '@genoffice/agent-core'
import type { OutlineBadge } from './deck-session'

type Action = NonNullable<AgentRunOptions['deckAction']>

/** Keep the reviewed plan within reach even when the last turn was stopped. */
export function DeckPlanActions({
  plan,
  zh,
  onSelect,
}: {
  plan: OutlineBadge
  zh: boolean
  onSelect: (action: Action, label: string) => void
}) {
  const title = zh ? '大纲' : 'Outline'
  const edit = zh ? '编辑大纲' : 'Edit outline'
  const templates = zh ? '更换模板' : 'Change template'
  const resume = zh ? '继续生成' : 'Resume'
  const label =
    plan.status === 'review'
      ? zh
        ? '上次的大纲'
        : 'Previous outline'
      : plan.status === 'complete'
        ? zh
          ? '已生成'
          : 'Created'
        : title
  const apply = (action: Action['action'], text: string) =>
    onSelect({ action, outlineId: plan.id }, text)
  const count = plan.status === 'partial' ? `${plan.done}/${plan.count}` : plan.count
  return (
    <div className="ai-plan-actions" role="group" aria-label={title}>
      <span>
        {label} · {count} {zh ? '页' : 'slides'}
      </span>
      {plan.status === 'blocked' ? (
        <span role="status">
          {zh ? '上次写入尚未确认，请核对文稿。' : 'Check the last slide write before continuing.'}
        </span>
      ) : (
        <>
          <button type="button" onClick={() => apply('edit', edit)}>
            {edit}
          </button>
          <button type="button" onClick={() => apply('templates', templates)}>
            {templates}
          </button>
          {(plan.status === 'partial' || plan.status === 'ready') && (
            <button
              className="ai-plan-resume"
              type="button"
              onClick={() => apply('resume', resume)}
            >
              {resume}
            </button>
          )}
        </>
      )}
    </div>
  )
}

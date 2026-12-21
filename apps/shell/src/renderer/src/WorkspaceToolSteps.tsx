import { useId, useState } from 'react'
import {
  Checkmark16Regular,
  ChevronRight16Regular,
  Clock16Regular,
  Dismiss16Regular,
  Document16Regular,
  ArrowRight16Regular,
  ClipboardTaskList16Regular,
} from '@fluentui/react-icons'
import type { TimelineWorkGroup, TimelineWorkStep } from './workspace-chat-timeline'
import {
  workspaceChatCopy,
  workspaceDisplayTitle,
  workspaceToolDisplayText,
  workspaceToolLabel,
  workspaceToolOutput,
  workspaceToolSummary,
  workspacePermissionText,
} from './workspace-chat-strings'

function safeDisplayUrl(value: string): string | null {
  return /^(?:https?:|data:image\/(?:png|jpeg|webp);base64,)/i.test(value) ? value : null
}

function Step({
  item,
  lang,
  running,
  awaiting,
}: {
  item: TimelineWorkStep
  lang: string
  running: boolean
  awaiting?: boolean
}) {
  const copy = workspaceChatCopy(lang)
  const zh = lang.startsWith('zh')
  if (item.kind === 'message') return <div className="agent-stream-note">{item.text}</div>
  if (item.kind === 'reasoning')
    return (
      <details className="agent-stream-note">
        <summary>{copy.reasoningSummary}</summary>
        {item.text}
      </details>
    )
  if (item.kind === 'permission')
    return (
      <details className="agent-stream-note">
        <summary>
          {workspacePermissionText(item.title, lang)} ·{' '}
          {item.reason === 'expired'
            ? copy.expired
            : item.reason === 'cancelled'
              ? copy.workStopped
              : item.state === 'denied'
                ? copy.denied
                : item.round?.approved
                  ? copy.allowedRound
                  : copy.allowedOnce}
        </summary>
        {workspacePermissionText(item.description, lang)}
      </details>
    )
  if (item.kind === 'file') {
    const label =
      item.operation === 'read'
        ? copy.fileRead
        : item.operation === 'created'
          ? copy.fileCreated
          : copy.fileUpdated
    return (
      <div className="workspace-chat-file-activity">
        <span className="workspace-chat-file-activity-mark" aria-hidden="true">
          <Document16Regular />
        </span>
        <span>{label}</span>
        <span className="workspace-chat-activity-summary" title={item.path}>
          {item.path}
        </span>
      </div>
    )
  }
  if (item.kind === 'plan') {
    return (
      <div className="workspace-chat-plan">
        <ol>
          {item.steps.map((step) => (
            <li className={step.status} key={step.id}>
              <span className="agent-step-icon" aria-hidden="true">
                {step.status === 'completed' ? (
                  <Checkmark16Regular />
                ) : step.status === 'failed' ? (
                  <Dismiss16Regular />
                ) : (
                  <Clock16Regular />
                )}
              </span>
              <span>{step.title}</span>
              <small>
                {
                  {
                    pending: zh ? '待处理' : 'Pending',
                    running: awaiting
                      ? zh
                        ? '等待审批'
                        : 'Awaiting approval'
                      : zh
                        ? '进行中'
                        : 'In progress',
                    completed: zh ? '已完成' : 'Done',
                    unconfirmed: zh ? '待核对' : 'Unconfirmed',
                    failed: zh ? '未完成' : 'Incomplete',
                  }[step.status]
                }
              </small>
            </li>
          ))}
        </ol>
      </div>
    )
  }
  const state =
    item.state === 'running'
      ? !running
        ? 'stopped'
        : awaiting
          ? 'waiting'
          : 'running'
      : item.state
  const status = {
    running: copy.toolRunning,
    waiting: zh ? '等待审批' : 'Awaiting approval',
    completed: zh ? '已执行' : 'Executed',
    failed: zh ? '失败' : 'Failed',
    denied: copy.denied,
    skipped: zh ? '已跳过' : 'Skipped',
    stopped: copy.workStopped,
  }[state]
  const label = workspaceToolLabel(item.name, lang)
  const detail = workspaceToolSummary(item.summary, lang)
  return (
    <details className={'workspace-chat-activity agent-tool-step ' + state}>
      <summary>
        <span className="workspace-chat-activity-mark" aria-hidden="true">
          {state === 'completed' ? (
            <Checkmark16Regular />
          ) : state === 'failed' || state === 'denied' ? (
            <Dismiss16Regular />
          ) : (
            <Clock16Regular />
          )}
        </span>
        <span className="agent-tool-name">{label}</span>
        <span className="workspace-chat-activity-summary" title={detail}>
          {detail !== item.name && detail !== label ? detail : ''}
        </span>
        <small>{status}</small>
        <ChevronRight16Regular className="agent-step-chevron" aria-hidden="true" />
      </summary>
      {item.display?.kind === 'images' && item.display.items?.length ? (
        <div className="workspace-chat-tool-images">
          {item.display.items.map((entry, index) => {
            const url = safeDisplayUrl(entry.url)
            return url ? (
              <img
                src={url}
                alt={workspaceDisplayTitle(entry.title, lang) ?? copy.toolResult(index + 1)}
                key={url + ':' + index}
              />
            ) : null
          })}
        </div>
      ) : null}
      {item.display?.kind === 'links' && item.display.items?.length ? (
        <div className="workspace-chat-tool-links">
          {item.display.items.map((entry, index) => {
            const url = safeDisplayUrl(entry.url)
            return url ? (
              <a href={url} target="_blank" rel="noreferrer" key={url + ':' + index}>
                {workspaceDisplayTitle(entry.title, lang) || url}
              </a>
            ) : null
          })}
        </div>
      ) : null}
      {item.display?.kind === 'text' && item.display.text ? (
        <pre>{workspaceToolDisplayText(item.display.text, lang)}</pre>
      ) : item.output ? (
        <pre>{workspaceToolOutput(item.output, lang)}</pre>
      ) : null}
    </details>
  )
}

export function WorkspaceToolSteps({ group, lang }: { group: TimelineWorkGroup; lang: string }) {
  const id = useId()
  const [open, setOpen] = useState(false)
  const zh = lang.startsWith('zh')
  const plan = group.steps.find((item) => item.kind === 'plan')
  const rows = group.steps.filter(
    (item) =>
      item.kind !== 'plan' &&
      !(
        plan &&
        item.kind === 'tool' &&
        item.name === 'agent.update_plan' &&
        item.state === 'completed'
      ),
  )
  const tools = rows.filter((item) => item.kind === 'tool')
  const files = new Set(rows.filter((item) => item.kind === 'file').map((item) => item.path))
  const completed = plan?.steps.filter((item) => item.status === 'completed').length ?? 0
  const issues = tools.filter(
    (t) => t.state !== 'completed' && (!group.running || t.state !== 'running'),
  ).length
  const pending =
    !group.running && plan?.steps.some((s) => s.status === 'unconfirmed' || s.status === 'failed')
  const last = rows.at(-1)
  const current = plan?.steps.find((step) => step.status === 'running')?.title
  const activity = tools.find((t) => t.state === 'running')
  const activityDetail = activity?.summary ? workspaceToolSummary(activity.summary, lang) : ''
  const activityLabel = activity ? workspaceToolLabel(activity.name, lang) : ''
  // Keep the start of the current paragraph stable as each chunk arrives.
  const latest = group.running && last?.kind === 'message' ? last.text.trimEnd() : ''
  const paragraph = latest
    .slice(latest.lastIndexOf('\n') + 1)
    .slice(0, 140)
    .replace(/[\x60*#>]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
  const preview =
    paragraph.length > 64 ? Array.from(paragraph).slice(0, 63).join('') + '…' : paragraph
  const doneLabel =
    tools.length > 0 && files.size > 0
      ? zh
        ? `已完成 ${tools.length} 步 · 修改 ${files.size} 个文件`
        : `Completed ${tools.length} ${tools.length === 1 ? 'step' : 'steps'} · ${files.size} ${files.size === 1 ? 'file' : 'files'} updated`
      : tools.length > 0
        ? zh
          ? `已完成 ${tools.length} 步`
          : `Completed ${tools.length} ${tools.length === 1 ? 'step' : 'steps'}`
        : plan
          ? zh
            ? `已完成 ${completed}/${plan.steps.length} 步`
            : `Completed ${completed}/${plan.steps.length} steps`
          : zh
            ? '查看思考过程'
            : 'View thinking'
  const label = group.awaitingApproval
    ? zh
      ? '等待确认'
      : 'Awaiting approval'
    : group.running
      ? activity
        ? activityLabel
        : current || preview || (zh ? '正在思考与处理…' : 'Thinking…')
      : issues
        ? zh
          ? '有操作未完成'
          : 'Incomplete actions'
        : pending
          ? zh
            ? '计划待核对'
            : 'Review plan'
          : doneLabel
  const liveDetail =
    group.running &&
    !group.awaitingApproval &&
    activity &&
    activityDetail &&
    activityDetail !== activity.name &&
    activityDetail !== activityLabel
      ? activityDetail
      : group.running && current && (group.awaitingApproval || activity)
        ? current
        : ''
  const tone = group.awaitingApproval
    ? 'waiting'
    : group.running
      ? 'active'
      : issues || pending
        ? 'attention'
        : 'done'
  return (
    <section className="workspace-chat-work-group" data-tone={tone}>
      <button
        type="button"
        className="workspace-chat-work-summary"
        aria-expanded={open}
        aria-controls={id}
        onClick={() => setOpen(!open)}
      >
        <span className="agent-group-icon" aria-hidden="true">
          {group.awaitingApproval ? (
            <Clock16Regular />
          ) : group.running ? (
            <span className="agent-step-pulse" />
          ) : tone === 'done' ? (
            <Checkmark16Regular />
          ) : plan ? (
            <ClipboardTaskList16Regular />
          ) : (
            <ArrowRight16Regular />
          )}
        </span>
        <strong title={label}>{label}</strong>
        {liveDetail && (
          <span className="agent-current-step" title={liveDetail}>
            {liveDetail}
          </span>
        )}
        {group.running && plan ? (
          <span className="agent-tool-tally">
            {completed}/{plan.steps.length}
          </span>
        ) : group.running && tools.length > 0 ? (
          <span className="agent-tool-tally">
            {zh
              ? tools.length + ' 步'
              : tools.length + (tools.length === 1 ? ' step' : ' steps')}
          </span>
        ) : !group.running && (issues > 0 || pending) && tools.length > 0 ? (
          <span className="agent-tool-tally">
            {zh
              ? tools.length + ' 次调用'
              : tools.length + (tools.length === 1 ? ' call' : ' calls')}
          </span>
        ) : null}
        <ChevronRight16Regular className="agent-step-chevron" aria-hidden="true" />
      </button>
      <div id={id} className="workspace-chat-work-steps" hidden={!open}>
        {open && plan && (
          <div className="agent-plan-tally">
            {zh ? '计划' : 'Plan'} {completed}/{plan.steps.length}
          </div>
        )}
        {open && plan && (
          <Step item={plan} lang={lang} running={group.running} awaiting={group.awaitingApproval} />
        )}
        {open &&
          rows.map((item) => (
            <Step
              item={item}
              lang={lang}
              running={group.running}
              awaiting={group.awaitingApproval}
              key={item.id}
            />
          ))}
      </div>
    </section>
  )
}

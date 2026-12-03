import { useCallback, useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import type {
  CoordinatorApi,
  CoordinatorCatalogRow,
  CoordinatorPilotReport,
  CoordinatorTaskRow,
} from '../../shared/coordinator-api'
import type { Binding } from '@bigdogoffice/office-coordinator/protocol'

declare global {
  interface Window {
    aiOfficeCoordinator?: CoordinatorApi
  }
}
const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e))
export function CoordinatorSettings({ lang }: { lang: string }) {
  const api = window.aiOfficeCoordinator,
    zh = lang.startsWith('zh')
  const [opened, setOpened] = useState(false),
    [state, setState] = useState<Awaited<ReturnType<CoordinatorApi['state']>>>()
  const [rooms, setRooms] = useState<CoordinatorCatalogRow[]>([]),
    [selection, setSelection] = useState('')
  const [senders, setSenders] = useState(''),
    [busy, setBusy] = useState(false),
    [error, setError] = useState('')
  const refresh = useCallback(async () => {
    if (!api) return
    const next = await api.state()
    setState(next)
    if (next.online) setRooms(await api.catalog().catch(() => []))
  }, [api])
  useEffect(() => {
    if (!opened) return
    void refresh().catch((e) => setError(errorText(e)))
    const focus = () => void refresh().catch(() => {})
    window.addEventListener('focus', focus)
    return () => window.removeEventListener('focus', focus)
  }, [opened, refresh])
  async function act(f: () => Promise<unknown>) {
    setBusy(true)
    setError('')
    try {
      await f()
      await refresh()
    } catch (e) {
      setError(errorText(e))
    } finally {
      setBusy(false)
    }
  }
  if (!api) return null
  const row = rooms.find((r) => JSON.stringify([r.connection, r.chat]) === selection)
  const toggle = (b: Binding) =>
    act(() =>
      api.bind({
        id: b.id,
        address: b.address,
        label: b.label,
        senders: b.senders,
        enabled: !b.enabled,
      }),
    )
  return (
    <details className="set-intg-details" onToggle={(e) => setOpened(e.currentTarget.open)}>
      <summary>{zh ? 'Mingle 通信与办公任务' : 'Mingle messaging and Office tasks'}</summary>
      {opened && (
        <div className="set-field-stack">
          {!state?.enabled ? (
            <button
              className="set-btn"
              disabled={busy}
              onClick={() => void act(() => api.enable())}
            >
              {zh ? '启用本机调度' : 'Enable local coordinator'}
            </button>
          ) : (
            <>
              <div className="office-task-actions">
                <button
                  className="set-btn"
                  disabled={busy}
                  onClick={() => void act(() => api.gateway())}
                >
                  {zh ? '打开 Mingle，连接聊天账号' : 'Open Mingle and connect a chat account'}
                </button>
                <button className="set-btn" disabled={busy} onClick={() => void act(refresh)}>
                  {zh ? '刷新会话' : 'Refresh conversations'}
                </button>
              </div>
              <p>
                {zh ? '办公项目' : 'Office project'} · {state.project?.name ?? '—'}{' '}
                <button
                  className="set-btn"
                  disabled={busy}
                  onClick={() =>
                    void act(async () => {
                      await window.aiOfficeWorkspaceAgent?.openWorkspace()
                    })
                  }
                >
                  {zh ? '选择工作目录' : 'Choose work folder'}
                </button>
              </p>
              {rooms.length > 0 ? (
                <>
                  <label>
                    {zh ? '接入的会话' : 'Conversation'}{' '}
                    <select value={selection} onChange={(e) => setSelection(e.target.value)}>
                      <option value="">{zh ? '选择会话' : 'Select a conversation'}</option>
                      {rooms.map((r) => (
                        <option
                          key={JSON.stringify([r.connection, r.chat])}
                          value={JSON.stringify([r.connection, r.chat])}
                        >
                          {r.platform} · {r.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    {zh
                      ? '允许派工的成员 ID（留空表示该会话已准入的成员）'
                      : 'Allowed sender IDs (empty for admitted members of this conversation)'}
                    <input value={senders} onChange={(e) => setSenders(e.target.value)} />
                  </label>
                  <button
                    className="set-btn"
                    disabled={!row || !state.project || busy}
                    onClick={() =>
                      row &&
                      void act(() =>
                        api.bind({
                          address: {
                            tenant: row.tenant,
                            connection: row.connection,
                            chat: row.chat,
                          },
                          label: row.name,
                          senders: senders.split(/[,，\s]+/u).filter(Boolean),
                          enabled: true,
                        }),
                      )
                    }
                  >
                    {zh ? '将该会话绑定到项目' : 'Bind conversation to project'}
                  </button>
                </>
              ) : (
                <p className="set-field-desc">
                  {zh
                    ? '在 Mingle 接入渠道并与机器人对话一次，然后刷新会话。'
                    : 'Connect the channel in Mingle and message the bot, then refresh.'}
                </p>
              )}
              {state.bindings.map((b) => (
                <div key={b.id}>
                  {b.label} ·{' '}
                  {b.enabled ? (zh ? '托管中' : 'Managed') : zh ? '原生路由' : 'Native route'}{' '}
                  <button className="set-btn" disabled={busy} onClick={() => void toggle(b)}>
                    {b.enabled
                      ? zh
                        ? '停用新委托'
                        : 'Stop new jobs'
                      : zh
                        ? '重新启用'
                        : 'Enable again'}
                  </button>
                  {state.bindings.some(
                    (t) => t.id !== b.id && t.enabled && t.projectId === b.projectId,
                  ) && (
                    <details>
                      <summary>
                        {zh ? '允许改发到哪些会话' : 'Allowed alternate recipients'}
                      </summary>
                      {state.bindings
                        .filter((t) => t.id !== b.id && t.enabled && t.projectId === b.projectId)
                        .map((t) => (
                          <label key={t.id}>
                            <input
                              type="checkbox"
                              disabled={busy}
                              checked={b.destinations?.includes(t.id) ?? false}
                              onChange={(e) => {
                                const destinations = e.target.checked
                                  ? [...(b.destinations ?? []), t.id]
                                  : (b.destinations ?? []).filter((id) => id !== t.id)
                                void act(() =>
                                  api.bind({
                                    id: b.id,
                                    address: b.address,
                                    label: b.label,
                                    senders: b.senders,
                                    enabled: b.enabled,
                                    destinations,
                                  }),
                                )
                              }}
                            />
                            {t.label}
                          </label>
                        ))}
                    </details>
                  )}
                  <ProjectMemory api={api} binding={b} zh={zh} />
                </div>
              ))}
            </>
          )}
          {error && <p role="alert">{error}</p>}
        </div>
      )}
    </details>
  )
}

function PilotCounts({
  api,
  bindingId,
  jobId,
  version,
  zh,
}: {
  api: CoordinatorApi
  bindingId: string
  jobId?: string
  version?: number
  zh: boolean
}) {
  const [open, setOpen] = useState(false),
    [r, setReport] = useState<CoordinatorPilotReport>(),
    [error, setError] = useState(false)
  useEffect(() => {
    if (!open) return
    if (typeof api.pilot !== 'function') {
      setError(true)
      return
    }
    let alive = true
    void api
      .pilot(bindingId, jobId)
      .then((report) => {
        if (alive) {
          setReport(report)
          setError(false)
        }
      })
      .catch(() => {
        if (alive) setError(true)
      })
    return () => {
      alive = false
    }
  }, [api, bindingId, jobId, version, open])
  return (
    <details onToggle={(e) => setOpen(e.currentTarget.open)}>
      <summary>{zh ? '验收统计' : 'Acceptance statistics'}</summary>
      {open && error && (
        <p role="status">
          {zh ? '当前宿主尚未提供验收统计。' : 'Acceptance statistics are currently unavailable.'}
        </p>
      )}
      {open && r && !error && (
        <>
          <p>
            {zh
              ? `额外人工决定 ${r.humanDecisions} 次`
              : `${r.humanDecisions} additional user decisions`}
          </p>
          <p>
            {zh
              ? `当前有 ${r.pendingWrites} 个办公步骤和 ${r.pendingDeliveries} 个投递分件待核对。`
              : `Awaiting verification for ${r.pendingWrites} Office steps and ${r.pendingDeliveries} delivery parts.`}
          </p>
          {r.pendingWithoutStepCount > 0 && (
            <p>
              {zh
                ? `另有 ${r.pendingWithoutStepCount} 项旧任务需要核对，原回执未给出具体步骤数。`
                : `${r.pendingWithoutStepCount} older jobs also need verification. Their receipts omit the step count.`}
            </p>
          )}
          <p>
            {zh
              ? `已自动恢复 ${r.recoveredAdmissions} 次受理、${r.recoveredWrites} 个办公步骤和 ${r.recoveredDeliveries} 个投递分件。`
              : `Automatically recovered ${r.recoveredAdmissions} admissions, ${r.recoveredWrites} Office steps and ${r.recoveredDeliveries} delivery parts.`}
          </p>
          <p>
            {zh
              ? `模型 ${r.modelTurns} 轮，累计等待 ${r.modelMs} ms。办公工具执行 ${r.toolMs} ms，交付渠道耗时 ${r.channelMs} ms。`
              : `${r.modelTurns} model calls, ${r.modelMs} ms of model waiting, ${r.toolMs} ms in Office tools and ${r.channelMs} ms in delivery.`}
          </p>
          {r.unmeasuredModelCalls > 0 && (
            <p>
              {zh
                ? `其中 ${r.unmeasuredModelCalls} 个模型调用缺少结束耗时。`
                : `Elapsed time is unavailable for ${r.unmeasuredModelCalls} model calls.`}
            </p>
          )}
          <p>
            {zh
              ? `写入回执 ${r.confirmedWrites} 份，其中已证实重复 ${r.duplicateWrites} 次。渠道发送回执 ${r.confirmedSends} 份，其中已证实重复 ${r.duplicateSends} 次。`
              : `${r.confirmedWrites} confirmed writes (${r.duplicateWrites} verified duplicates). ${r.confirmedSends} channel sends (${r.duplicateSends} verified duplicates).`}
          </p>
          {r.incompleteEvidence > 0 && (
            <p>
              {zh
                ? '部分回执缺少完整的操作或渠道标识，重复计数仅包括能核实的记录。'
                : 'Some receipts lack operation or channel IDs. Duplicate counts include only verified records.'}
            </p>
          )}
        </>
      )}
    </details>
  )
}
function ProjectMemory({
  api,
  binding,
  zh,
}: {
  api: CoordinatorApi
  binding: Binding
  zh: boolean
}) {
  const [notes, setNotes] = useState<Awaited<ReturnType<CoordinatorApi['memories']>>>([]),
    [stats, setStats] = useState<Awaited<ReturnType<CoordinatorApi['metrics']>>>({}),
    [error, setError] = useState('')
  const refresh = async () => {
    const [n, s] = await Promise.all([api.memories(binding.id), api.metrics(binding.id)])
    setNotes(n)
    setStats(s)
  }
  const save = async (note: Parameters<CoordinatorApi['memory']>[0]) => {
    try {
      await api.memory(note)
      await refresh()
      setError('')
      return true
    } catch (e) {
      setError(errorText(e))
      return false
    }
  }
  return (
    <details
      onToggle={(e) => {
        if (e.currentTarget.open) void refresh().catch((e) => setError(errorText(e)))
      }}
    >
      <summary>{zh ? '项目记忆与会话统计' : 'Project memory and conversation statistics'}</summary>
      <PilotCounts api={api} bindingId={binding.id} zh={zh} />
      {stats.receipt_ms && (
        <p>
          P50 {stats.receipt_ms.p50} ms · P95 {stats.receipt_ms.p95} ms
        </p>
      )}
      {notes.map((n) => (
        <p key={n.kind + n.source}>
          {n.value}{' '}
          <button
            type="button"
            onClick={() =>
              void save({
                source: n.source,
                subject: n.subject,
                kind: n.kind,
                bindingId: binding.id,
                value: null,
              })
            }
          >
            {zh ? '停止引用' : 'Remove from memory'}
          </button>
        </p>
      ))}
      <form
        onSubmit={(e) => {
          e.preventDefault()
          const form = e.currentTarget
          const value = String(new FormData(form).get('rule') ?? '').trim()
          if (value)
            void save({
              bindingId: binding.id,
              source: crypto.randomUUID(),
              subject: binding.projectId,
              kind: 'project',
              value,
            }).then((ok) => {
              if (ok) form.reset()
            })
        }}
      >
        <label>
          {zh ? '项目模板或规则' : 'Project template or rule'}{' '}
          <input name="rule" required maxLength={2000} />
        </label>{' '}
        <button>{zh ? '保存规则' : 'Save rule'}</button>
      </form>
      {error && <p role="alert">{error}</p>}
    </details>
  )
}

function TaskHistory({
  api,
  row,
  zh,
}: {
  api: CoordinatorApi
  row: CoordinatorTaskRow
  zh: boolean
}) {
  type History = Awaited<ReturnType<CoordinatorApi['history']>>
  const [open, setOpen] = useState(false),
    [history, setHistory] = useState<History>(),
    [error, setError] = useState(''),
    [loading, setLoading] = useState(false)
  useEffect(() => {
    if (!open) return
    let alive = true
    void api
      .history({ id: row.id })
      .then((data) => {
        if (alive) {
          setHistory(data)
          setError('')
        }
      })
      .catch((e) => {
        if (alive) setError(errorText(e))
      })
    return () => {
      alive = false
    }
  }, [api, row.id, row.version, open])
  async function more() {
    if (!history || history.next === null) return
    setLoading(true)
    try {
      const next = await api.history({ id: row.id, offset: history.next, version: history.version })
      setHistory((old) =>
        next.offset && old?.version === next.version
          ? { ...next, entries: [...old.entries, ...next.entries] }
          : next,
      )
    } catch (e) {
      setError(errorText(e))
    } finally {
      setLoading(false)
    }
  }
  const titles = zh
    ? { brief: '委托要求', file: '保存版本', delivery: '渠道投递', decision: '用户决定' }
    : {
        brief: 'Brief',
        file: 'Saved version',
        delivery: 'Channel delivery',
        decision: 'User decision',
      }
  const labels: Record<string, string> = {
    confirmed: '已确认',
    pending: '待投递',
    started: '已开始',
    unknown: '待核对',
    not_applied: '未送达',
    allow: '同意',
    deny: '拒绝',
    answer: '已答复',
    reconcile: '已核对',
    amend: '补充要求',
    cancel: '取消',
    pause: '暂停',
    resume: '继续',
    retry: '重试',
    resend: '补发',
    delivered: '核实送达',
    undelivered: '核实未送达',
    retarget: '更改收件方',
  }
  return (
    <details onToggle={(e) => setOpen(e.currentTarget.open)}>
      <summary>{zh ? '要求、版本与回执' : 'Brief, versions and receipts'}</summary>
      {open &&
        history?.entries.map((entry, i) => (
          <p key={i}>
            <strong>{titles[entry.kind]}</strong>
            {entry.version ? ' · v' + entry.version : ''}
            <br />
            {entry.kind === 'decision' && zh ? (labels[entry.label] ?? entry.label) : entry.label}
            {entry.state ? ' · ' + (zh ? (labels[entry.state] ?? entry.state) : entry.state) : ''}
            {entry.hash && (
              <>
                <br />
                SHA-256 <code>{entry.hash}</code>
              </>
            )}
            {entry.receipt && (
              <>
                <br />
                {zh ? '记录 ID' : 'Record ID'} <code>{entry.receipt}</code>
              </>
            )}
          </p>
        ))}
      {open && history && (
        <PilotCounts
          api={api}
          bindingId={row.bindingId}
          jobId={row.id}
          version={row.version}
          zh={zh}
        />
      )}
      {open && history?.next != null && (
        <button type="button" disabled={loading} onClick={() => void more()}>
          {zh ? '查看更多记录' : 'More records'}
        </button>
      )}
      {open && error && <p role="alert">{error}</p>}
    </details>
  )
}
export function CoordinatorTasks({
  lang,
  historyOnly = false,
}: {
  lang: string
  historyOnly?: boolean
}) {
  const api = window.aiOfficeCoordinator,
    zh = lang.startsWith('zh')
  const [rows, setRows] = useState<CoordinatorTaskRow[]>([]),
    [error, setError] = useState(''),
    [working, setWorking] = useState('')
  useEffect(() => {
    if (!api) return
    let alive = true,
      pending = false
    const poll = async () => {
      if (pending || document.hidden) return
      pending = true
      try {
        const r = await api.tasks()
        if (alive) setRows(r)
      } catch (e) {
        if (alive) setError(errorText(e))
      } finally {
        pending = false
      }
    }
    void poll()
    const timer = setInterval(() => void poll(), 1200)
    return () => {
      alive = false
      clearInterval(timer)
    }
  }, [api])
  async function control(
    row: CoordinatorTaskRow,
    input: Pick<
      Parameters<CoordinatorApi['control']>[0],
      'action' | 'text' | 'decisionId' | 'deliveryId' | 'destinationId' | 'allowRound'
    >,
  ) {
    if (!api) return
    setWorking(row.id)
    setError('')
    try {
      await api.control({
        jobId: row.id,
        bindingId: row.bindingId,
        requestId: crypto.randomUUID(),
        expectedRevision: row.version,
        ...input,
      })
      setRows(await api.tasks())
      return true
    } catch (e) {
      setError(errorText(e))
      return false
    } finally {
      setWorking('')
    }
  }
  if (!rows.length && !error)
    return historyOnly ? null : <p>{zh ? '暂无通信任务。' : 'No messaging tasks yet.'}</p>
  return (
    <section aria-label={zh ? '通信办公任务' : 'Messaging jobs'}>
      {rows.map((row) => (
        <details key={row.id} className="office-task-item" data-coordinator-task={row.id}>
          <summary>
            <strong>{row.title}</strong> · {row.status}
          </summary>
          <p>
            {row.origin.chat}
            {row.origin.thread ? ' / ' + row.origin.thread : ''} ·{' '}
            {zh ? '要求版本' : 'Brief revision'} {row.revision}
          </p>
          {api && <TaskHistory api={api} row={row} zh={zh} />}
          {!historyOnly &&
            row.stage !== 'cancelled' &&
            (row.targets.length > 1 || row.recipientRequest) && (
              <form
                onSubmit={(e) => {
                  e.preventDefault()
                  const destinationId = String(new FormData(e.currentTarget).get('to'))
                  void control(row, {
                    action: 'retarget',
                    destinationId,
                    decisionId: row.recipientRequest?.id,
                  })
                }}
              >
                <label>
                  {zh ? '授权收件会话' : 'Authorized recipient'}{' '}
                  <select name="to" defaultValue={row.destination}>
                    {row.targets.map((t) => (
                      <option key={t.id} value={t.id}>
                        {t.label}
                      </option>
                    ))}
                  </select>
                </label>{' '}
                <button disabled={!!working}>{zh ? '确认收件目标' : 'Confirm recipient'}</button>
              </form>
            )}
          {row.children
            .filter((c) => c.taskId)
            .map((c) => (
              <button
                type="button"
                key={c.taskId}
                onClick={() =>
                  void window.aiOfficeTasks
                    ?.openSession(c.taskId!)
                    .catch((e) => setError(errorText(e)))
                }
              >
                {zh ? '查看办公过程与成果' : 'Open Office task and evidence'} · {c.state}
              </button>
            ))}
          {!historyOnly && row.question?.kind === 'approval' && (
            <p>
              {row.question.text}{' '}
              <button
                disabled={!!working}
                onClick={() => void control(row, { action: 'allow', decisionId: row.question?.id })}
              >
                {zh ? '同意本次' : 'Allow once'}
              </button>{' '}
              {row.question.allowRound && (
                <button
                  disabled={!!working}
                  onClick={() =>
                    void control(row, {
                      action: 'allow',
                      allowRound: true,
                      decisionId: row.question?.id,
                    })
                  }
                >
                  {zh ? '允许本轮' : 'Allow this round'}
                </button>
              )}
              <button
                disabled={!!working}
                onClick={() => void control(row, { action: 'deny', decisionId: row.question?.id })}
              >
                {zh ? '拒绝' : 'Deny'}
              </button>
            </p>
          )}
          {!historyOnly && row.question?.kind === 'conflict' && (
            <button
              disabled={!!working}
              onClick={() =>
                void control(row, { action: 'reconcile', decisionId: row.question?.id })
              }
            >
              {zh ? '已核对文件，继续' : 'I checked the file, continue'}
            </button>
          )}
          {row.parts
            .filter(
              (p) =>
                !p.supersededBy &&
                (p.command.part.kind === 'file' ||
                  (!p.command.part.notice &&
                    ['unknown', 'not_applied'].includes(p.receipt?.state ?? ''))),
            )
            .map((p) => (
              <p key={p.command.deliveryId}>
                {p.command.part.artifact?.name ?? (zh ? '回复正文' : 'Reply')} ·{' '}
                {p.receipt?.reason ?? p.receipt?.state ?? (zh ? '待投递' : 'Queued')}
                {p.command.briefRevision !== row.revision && (
                  <span>
                    {' '}
                    · {zh ? '要求版本' : 'Brief revision'} {p.command.briefRevision}
                  </span>
                )}
                {!historyOnly && !p.reviewed && p.receipt?.state === 'unknown' && (
                  <button
                    disabled={!!working}
                    onClick={() =>
                      void control(row, {
                        action: 'delivered',
                        deliveryId: p.command.deliveryId,
                        text: zh
                          ? '已在收件会话核实送达'
                          : 'Verified in the receiving conversation',
                      })
                    }
                  >
                    {zh ? '已核实送达' : 'Verified delivered'}
                  </button>
                )}
                {!historyOnly &&
                  !p.reviewed &&
                  (p.receipt?.state === 'unknown' || p.receipt?.state === 'not_applied') &&
                  (row.stage === 'returning' && p.command.briefRevision === row.revision ? (
                    <button
                      disabled={!!working}
                      onClick={() =>
                        void control(row, {
                          action: 'resend',
                          deliveryId: p.command.deliveryId,
                          text: zh
                            ? '已核实未送达，重新投递该项'
                            : 'Verified missing, resend this item',
                        })
                      }
                    >
                      {zh ? '已核实未送达，补发该项' : 'Verified missing, resend'}
                    </button>
                  ) : (
                    <button
                      disabled={!!working}
                      onClick={() =>
                        void control(row, {
                          action: 'undelivered',
                          deliveryId: p.command.deliveryId,
                          text: zh ? '已核实当时未送达' : 'Verified that it was not delivered',
                        })
                      }
                    >
                      {zh ? '登记未送达' : 'Record as undelivered'}
                    </button>
                  ))}
              </p>
            ))}
          {!historyOnly && row.stage !== 'cancelled' && (
            <form
              onSubmit={(e) => {
                e.preventDefault()
                const form = e.currentTarget
                const text = String(new FormData(form).get('note') ?? '').trim()
                if (text)
                  void control(row, {
                    action: ['clarification', 'routing'].includes(row.question?.kind ?? '')
                      ? 'answer'
                      : 'amend',
                    text,
                    decisionId: row.question?.id,
                  }).then((ok) => {
                    if (ok) form.reset()
                  })
              }}
            >
              <label>
                {['clarification', 'routing'].includes(row.question?.kind ?? '')
                  ? row.question?.text
                  : zh
                    ? '补充要求'
                    : 'Amend brief'}{' '}
                <input name="note" required maxLength={32000} />
              </label>{' '}
              <button disabled={!!working}>{zh ? '提交' : 'Submit'}</button>
            </form>
          )}
          {!historyOnly &&
            row.stage === 'office' &&
            ['running', 'queued', 'preparing', 'waiting_device', 'waiting_resource'].includes(
              row.children.at(-1)?.state ?? '',
            ) && (
              <button disabled={!!working} onClick={() => void control(row, { action: 'pause' })}>
                {zh ? '暂停办公处理' : 'Pause Office work'}
              </button>
            )}
          {!historyOnly && row.stage === 'office' && row.children.at(-1)?.state === 'paused' && (
            <button disabled={!!working} onClick={() => void control(row, { action: 'resume' })}>
              {zh ? '继续办公处理' : 'Resume Office work'}
            </button>
          )}
          {!historyOnly && row.stage === 'failed' && row.children.at(-1)?.state === 'failed' && (
            <button disabled={!!working} onClick={() => void control(row, { action: 'retry' })}>
              {zh ? '重试办公任务' : 'Retry Office work'}
            </button>
          )}
          {!historyOnly && !['completed', 'failed', 'cancelled'].includes(row.stage) && (
            <button disabled={!!working} onClick={() => void control(row, { action: 'cancel' })}>
              {zh ? '取消未执行工作' : 'Cancel remaining work'}
            </button>
          )}
        </details>
      ))}
      {error && <p role="alert">{error}</p>}
    </section>
  )
}

export function CoordinatorInbox({ lang }: { lang: string }) {
  const zh = lang.startsWith('zh'),
    dialog = useRef<HTMLDialogElement>(null)
  const [enabled, setEnabled] = useState(false),
    [active, setActive] = useState(0),
    [open, setOpen] = useState(false)
  useEffect(() => {
    let alive = true
    const read = () => {
      if (document.hidden) return
      void window.aiOfficeCoordinator
        ?.activity()
        .then((s) => {
          if (alive) {
            setEnabled(s.enabled)
            setActive(s.active)
          }
        })
        .catch(() => {})
    }
    read()
    const timer = setInterval(read, 4000)
    return () => {
      alive = false
      clearInterval(timer)
    }
  }, [])
  useEffect(() => {
    if (open) dialog.current?.showModal()
  }, [open])
  if (!enabled) return null
  const title = zh ? '通信任务' : 'Messaging tasks'
  return (
    <>
      <button
        type="button"
        className="workspace-chat-utility-btn"
        onClick={() => setOpen(true)}
        aria-haspopup="dialog"
      >
        {title}
        {active ? ` (${active})` : ''}
      </button>
      {open &&
        createPortal(
          <dialog
            ref={dialog}
            className="work-records-dialog"
            aria-label={title}
            onClose={() => setOpen(false)}
          >
            <div className="work-records-header">
              <strong>{title}</strong>
              <button onClick={() => dialog.current?.close()}>{zh ? '关闭' : 'Close'}</button>
            </div>
            <div className="office-task-panel">
              <CoordinatorTasks lang={lang} />
            </div>
          </dialog>,
          document.body,
        )}
    </>
  )
}

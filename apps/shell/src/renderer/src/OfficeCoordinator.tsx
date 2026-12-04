import { useCallback, useEffect, useRef, useState } from 'react'
import { ChevronRight16Regular, MailInbox24Regular } from '@fluentui/react-icons'
import { ActivityPanel, activityTime } from './ActivityPanel'
import type {
  CoordinatorApi,
  CoordinatorCatalogRow,
  CoordinatorPilotReport,
  CoordinatorTaskRow,
  MessageActivity,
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
    [operation, setOperation] = useState<'gateway' | 'action' | null>(null),
    [error, setError] = useState('')
  const busy = operation !== null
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
  async function act(f: () => Promise<unknown>, kind: 'gateway' | 'action' = 'action') {
    setOperation(kind)
    setError('')
    try {
      await f()
      await refresh()
    } catch (e) {
      setError(errorText(e))
    } finally {
      setOperation(null)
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
                  aria-busy={operation === 'gateway'}
                  onClick={() => void act(() => api.gateway(), 'gateway')}
                >
                  {operation === 'gateway'
                    ? zh
                      ? '正在准备本机通信网关…'
                      : 'Preparing the local chat gateway…'
                    : zh
                      ? '打开 Mingle，连接聊天账号'
                      : 'Open Mingle and connect a chat account'}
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
function TaskMessages({
  api,
  row,
  zh,
  markRead,
}: {
  api: CoordinatorApi
  row: CoordinatorTaskRow
  zh: boolean
  markRead?: (through: number, jobId: string, from: number) => Promise<void>
}) {
  const [before, setBefore] = useState<number>()
  const [page, setPage] = useState<Awaited<ReturnType<CoordinatorApi['messages']>>>()
  const [error, setError] = useState(''),
    [retry, setRetry] = useState(0)
  const readIntent = useRef(row.through)
  useEffect(() => {
    let alive = true
    void api
      .messages(row.id, before)
      .then((result) => {
        if (!alive) return
        setPage(result)
        setError('')
        const through = readIntent.current
        readIntent.current = 0
        const tickets = result.items.map((item) => item.ticket).filter((n) => n > 0 && n <= through)
        if (markRead && tickets.length && !document.hidden)
          void markRead(Math.max(...tickets), row.id, Math.min(...tickets))
      })
      .catch((e) => {
        if (alive) setError(errorText(e))
      })
    return () => {
      alive = false
    }
  }, [api, row.id, row.through, row.unread, row.version, before, markRead, retry])
  function navigate(cursor?: number) {
    readIntent.current = row.through
    setPage(undefined)
    setBefore(cursor)
  }
  if (error)
    return (
      <p role="alert">
        {error}{' '}
        <button type="button" onClick={() => setRetry(retry + 1)}>
          {zh ? '重试' : 'Retry'}
        </button>
      </p>
    )
  if (!page) return <p role="status">{zh ? '正在读取消息…' : 'Loading messages…'}</p>
  if (!page.items.length) return null
  const unread = page.items.map((item) => item.ticket).filter((n) => n > 0)
  return (
    <section className="activity-recent">
      <h4>
        {before ? (zh ? '较早消息' : 'Earlier messages') : zh ? '最近消息' : 'Recent messages'}
      </h4>
      <ul>
        {[...page.items].reverse().map((message) => (
          <li key={message.cursor}>
            {message.text && <p>{message.text}</p>}
            {message.files.map((file, i) => (
              <span className="activity-filename" key={i}>
                {file}
              </span>
            ))}
          </li>
        ))}
      </ul>
      <div className="office-task-actions">
        {page.before !== null && (
          <button type="button" onClick={() => navigate(page.before!)}>
            {zh ? '更早消息' : 'Earlier messages'}
          </button>
        )}
        {before !== undefined && (
          <button type="button" onClick={() => navigate()}>
            {zh ? '返回最新' : 'Back to latest'}
          </button>
        )}
        {markRead && unread.length > 0 && (
          <button
            type="button"
            onClick={() => void markRead(Math.max(...unread), row.id, Math.min(...unread))}
          >
            {zh ? '标为已读' : 'Mark as read'}
          </button>
        )}
      </div>
    </section>
  )
}

export function CoordinatorTasks({
  lang,
  historyOnly = false,
  onRead,
}: {
  lang: string
  historyOnly?: boolean
  onRead?(activity: MessageActivity): void
}) {
  const api = window.aiOfficeCoordinator,
    zh = lang.startsWith('zh')
  const [rows, setRows] = useState<CoordinatorTaskRow[]>([]),
    [error, setError] = useState(''),
    [working, setWorking] = useState('')
  const [loadError, setLoadError] = useState(''),
    [loaded, setLoaded] = useState(false)
  const [filter, setFilter] = useState<'all' | 'unread'>('all'),
    [expanded, setExpanded] = useState('')
  const request = useRef<symbol | null>(null)
  const refresh = useCallback(async () => {
    if (!api) return
    const version = Symbol()
    request.current = version
    try {
      const result = await api.tasks()
      if (version === request.current) {
        setRows(result)
        setLoaded(true)
        setLoadError('')
      }
    } catch (e) {
      if (version === request.current) setLoadError(errorText(e))
    }
  }, [api])
  useEffect(() => {
    if (!api) return
    let pending = false
    const poll = async () => {
      if (pending || document.hidden) return
      pending = true
      try {
        await refresh()
      } finally {
        pending = false
      }
    }
    void poll()
    const timer = setInterval(() => void poll(), 1200)
    document.addEventListener('visibilitychange', poll)
    return () => {
      request.current = null
      clearInterval(timer)
      document.removeEventListener('visibilitychange', poll)
    }
  }, [api, refresh])
  const markRead = useCallback(
    async (through: number, jobId?: string, from?: number) => {
      if (!api || !through || historyOnly) return
      try {
        const activity = await api.markMessagesRead(through, jobId, from)
        onRead?.(activity)
        setError('')
        await refresh()
      } catch (e) {
        setError(errorText(e))
      }
    },
    [api, historyOnly, onRead, refresh],
  )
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
      await refresh()
      return true
    } catch (e) {
      setError(errorText(e))
      return false
    } finally {
      setWorking('')
    }
  }
  if (!api || (historyOnly && !rows.length && !loadError)) return null
  const visibleRows = rows.filter(
    (r) => historyOnly || filter === 'all' || r.unread > 0 || r.id === expanded,
  )
  const through = rows.reduce((max, row) => Math.max(max, row.through), 0)
  const stageNames: Record<string, string> = {
    materials: 'Preparing files',
    planning: 'Received',
    office: 'In progress',
    returning: 'Delivering',
    completed: 'Completed',
    cancelled: 'Cancelled',
    failed: 'Incomplete',
  }
  return (
    <section className="activity-messages" aria-label={zh ? '通信办公任务' : 'Messaging jobs'}>
      {historyOnly ? (
        <h3>{zh ? '通信任务记录' : 'Messaging history'}</h3>
      ) : (
        <div className="activity-list-tools activity-message-filters">
          <nav aria-label={zh ? '消息筛选' : 'Message filter'}>
            {(['all', 'unread'] as const).map((key) => (
              <button
                type="button"
                key={key}
                aria-pressed={filter === key}
                onClick={() => {
                  setFilter(key)
                  setExpanded('')
                }}
              >
                {key === 'all' ? (zh ? '全部' : 'All') : zh ? '未读' : 'Unread'}
              </button>
            ))}
          </nav>
          {through > 0 && (
            <button type="button" onClick={() => void markRead(through)}>
              {zh ? '全部标为已读' : 'Mark all as read'}
            </button>
          )}
        </div>
      )}
      {loadError && <p role="alert">{loadError}</p>}
      {!loaded && !loadError && <p role="status">{zh ? '正在读取消息…' : 'Loading messages…'}</p>}
      {loaded && !loadError && !visibleRows.length && (
        <div className="activity-empty">
          <MailInbox24Regular aria-hidden="true" />
          <strong>
            {filter === 'unread'
              ? zh
                ? '未读消息已清空'
                : 'You’re all caught up'
              : zh
                ? '暂无通信任务'
                : 'No messaging tasks yet'}
          </strong>
          {filter === 'all' && (
            <span>
              {zh
                ? '已绑定会话发来的任务会出现在这里。'
                : 'Tasks from your connected conversations will appear here.'}
            </span>
          )}
        </div>
      )}
      {visibleRows.map((row) => (
        <details
          key={row.id}
          open={expanded === row.id}
          className="office-task-item activity-message-row"
          data-unread={!historyOnly && row.unread > 0}
          data-coordinator-task={row.id}
        >
          <summary
            onClick={(event) => {
              event.preventDefault()
              const opening = expanded !== row.id
              setExpanded(opening ? row.id : '')
            }}
          >
            <ChevronRight16Regular className="activity-chevron" aria-hidden="true" />
            <div className="activity-summary-text">
              <div className="activity-row-head">
                <strong>{row.title}</strong>
                <time dateTime={new Date(row.updatedAt).toISOString()}>
                  {activityTime(row.updatedAt, lang)}
                </time>
              </div>
              <div className="activity-row-meta">
                <span className="activity-source">{row.sourceLabel}</span>
                <span className="activity-state" data-attention={!!row.question}>
                  {zh ? row.status.split(/[，。]/u)[0] : (stageNames[row.stage] ?? row.stage)}
                </span>
                {!historyOnly && row.unread > 0 && (
                  <span className="activity-unread-label">
                    {zh ? `${row.unread} 条未读` : `${row.unread} unread`}
                  </span>
                )}
              </div>
              {row.preview && row.preview !== row.title && expanded !== row.id && (
                <span className="activity-preview">{row.preview}</span>
              )}
            </div>
          </summary>
          <div className="activity-message-detail">
            {expanded === row.id && (
              <TaskMessages
                api={api}
                row={row}
                zh={zh}
                markRead={historyOnly ? undefined : markRead}
              />
            )}
            <div className="activity-detail-meta">
              {zh ? '要求版本' : 'Brief revision'} {row.revision}
              {row.origin.thread && <span> · {row.origin.thread}</span>}
            </div>
            {/[，。]/u.test(row.status) && <p>{row.status}</p>}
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
                  onClick={() =>
                    void control(row, { action: 'allow', decisionId: row.question?.id })
                  }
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
                  onClick={() =>
                    void control(row, { action: 'deny', decisionId: row.question?.id })
                  }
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
          </div>
        </details>
      ))}
      {error && <p role="alert">{error}</p>}
    </section>
  )
}

export function CoordinatorInbox({ lang }: { lang: string }) {
  const api = window.aiOfficeCoordinator
  const zh = lang.startsWith('zh')
  const [activity, setActivity] = useState<(MessageActivity & { enabled: boolean }) | null>(null)
  const [open, setOpen] = useState(false)
  const readVersion = useRef<symbol | null>(null)
  const acceptRead = useCallback((snapshot: MessageActivity) => {
    readVersion.current = null
    setActivity({ ...snapshot, enabled: true })
  }, [])
  useEffect(() => {
    if (!api) return
    let pending = false
    const poll = async () => {
      if (pending || document.hidden) return
      pending = true
      const version = Symbol()
      readVersion.current = version
      try {
        const snapshot = await api.activity()
        if (version === readVersion.current) {
          setActivity(snapshot)
          if (!snapshot.enabled) setOpen(false)
        }
      } catch {
        // Keep the last confirmed badge until the next successful read.
      } finally {
        pending = false
      }
    }
    void poll()
    const timer = setInterval(poll, 2000)
    document.addEventListener('visibilitychange', poll)
    window.addEventListener('focus', poll)
    return () => {
      readVersion.current = null
      clearInterval(timer)
      document.removeEventListener('visibilitychange', poll)
      window.removeEventListener('focus', poll)
    }
  }, [api])
  if (!activity?.enabled) return null
  return (
    <ActivityPanel
      kind="messages"
      lang={lang}
      title={zh ? '通信任务' : 'Messaging tasks'}
      open={open}
      setOpen={setOpen}
      unread={activity.unread}
      latest={activity.latest}
      status={activity.active ? `${activity.active} ${zh ? '进行中' : 'active'}` : ''}
    >
      {open && <CoordinatorTasks lang={lang} onRead={acceptRead} />}
    </ActivityPanel>
  )
}

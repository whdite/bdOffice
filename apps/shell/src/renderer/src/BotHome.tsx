import { useCallback, useEffect, useRef, useState } from 'react'
import {
  Add16Regular,
  Alert20Regular,
  ArrowRight16Regular,
  Beaker20Regular,
  Board20Regular,
  BookOpen20Regular,
  Chat20Regular,
  Checkmark16Regular,
  ClipboardTask20Regular,
  Copy16Regular,
  Document16Regular,
  Flash20Regular,
  Folder16Regular,
  MailInbox20Regular,
  PlugConnected20Regular,
} from '@fluentui/react-icons'
import type {
  BotApi,
  BotChoice,
  BotHome as HomeData,
  BotItem,
  BotSettings,
} from '../../shared/bot-api'
import type { AgentSessionSummary, WorkspaceDescriptor } from '../../shared/workspace-agent-api'
import { attachmentFileType } from '../../shared/workspace-file-types'
import { validWechatAccountId, windowFeedText } from '../../shared/wechat-observations'
import { useI18n } from './locale'
import { WorkspaceChat } from './WorkspaceChat'
import { BotAutomations } from './BotAutomations'
import { botChoices, botItemStatus, botLane } from '@genoffice/project-store/bot-board'
import { BotTodoBoard } from './BotTodoBoard'
import { BotNotices } from './BotNotices'
import { BotWechatInbox } from './BotWechatInbox'
import { DogIllustration } from './DogIllustration'
import { PetSettings } from './desktop-pet/PetSettings'
import avatar from './assets/chat-icon.svg'
import './bot-home.css'

const chinese = (lang: string) => lang.startsWith('zh')
const errorText = (error: unknown, zh: boolean) => {
  const message = error instanceof Error ? error.message : String(error)
  if (message.includes('bot_revision_changed'))
    return zh
      ? '这项内容刚有更新，请查看最新版本。'
      : 'This item changed. Review the current version.'
  if (message.includes('bot_disabled')) return zh ? '大狗 Bot 已关闭。' : 'BigDog Bot is off.'
  if (message.includes('bot_invalid_wechat_account'))
    return zh ? '请输入桥接工具显示的有效账号 ID。' : 'Enter a valid account ID from your bridge.'
  if (message.includes('bot_account_not_bound') || message.includes('bot_receiver_changed'))
    return zh
      ? '接收端或绑定已变更，请查看当前账号列表。'
      : 'The receiver or binding changed. Check the current account list.'
  if (message.includes('bot_workspace_changed'))
    return zh ? '工作区已切换，请重新打开 Bot。' : 'The workspace changed. Reopen the bot.'
  if (message.includes('bot_invalid_time'))
    return zh ? '请选择未来的提醒时间。' : 'Choose a future time.'
  if (message.includes('bot_handoff_pending'))
    return zh
      ? '正在准备任务材料，请稍后再发送。'
      : 'Task materials are being prepared. Try again once ready.'
  if (message.includes('bot_result_changed'))
    return zh
      ? '这份交付的文件或版本已变化，请到任务会话核对。'
      : 'The file or task has changed. Check the latest result in the task chat.'
  return message
}

export function BotSettingsPane({ onOpen }: { onOpen: () => void }) {
  const { lang } = useI18n(),
    zh = chinese(lang)
  const api = window.bigDogBot
  const bridgeState = zh
    ? { online: '在线', offline: '离线', waiting: '等待首次上报' }
    : { online: 'Online', offline: 'Offline', waiting: 'Waiting for first report' }
  const [settings, setSettings] = useState<BotSettings>()
  const [busy, setBusy] = useState(false),
    [error, setError] = useState(''),
    [copied, setCopied] = useState<string | null>(null),
    [accountDraft, setAccountDraft] = useState('')
  useEffect(() => {
    if (!api) return
    let active = true,
      version = 0
    const refresh = () => {
      const n = ++version
      void api
        .settings()
        .then((s) => {
          if (active && n === version) setSettings(s)
        })
        .catch((e) => {
          if (active) setError(errorText(e, zh))
        })
    }
    const off = api.onChanged(refresh)
    refresh()
    const timer = window.setInterval(refresh, 30_000)
    return () => {
      active = false
      off()
      window.clearInterval(timer)
    }
  }, [api, zh])
  const configure = async (patch: Parameters<BotApi['configure']>[0]) => {
    if (!api || busy) return
    setBusy(true)
    setError('')
    setCopied(null)
    try {
      setSettings(await api.configure(patch))
    } catch (e) {
      setError(errorText(e, zh))
    } finally {
      setBusy(false)
    }
  }
  const copyConnection = async (accountId?: string) => {
    if (!api || !settings?.receiverId) return
    setError('')
    try {
      await api.copyConnection(
        accountId ? { receiverId: settings.receiverId, accountId } : undefined,
      )
      setCopied(accountId ?? '')
    } catch (e) {
      setError(errorText(e, zh))
    }
  }
  const changeAccount = async (accountId: string, action: 'bind' | 'unbind') => {
    if (!api || !settings?.receiverId || busy) return
    setBusy(true)
    setCopied(null)
    setError('')
    try {
      setSettings(await api.setWechatAccount(settings.receiverId, accountId, action))
      if (action === 'bind') {
        setAccountDraft('')
        await copyConnection(accountId)
      }
    } catch (e) {
      setError(errorText(e, zh))
    } finally {
      setBusy(false)
    }
  }
  return (
    <section className="bot-settings" aria-label={zh ? '实验功能' : 'Experiments'}>
      <header className="bot-lab-heading">
        <span className="bot-lab-symbol">
          <Beaker20Regular aria-hidden="true" />
        </span>
        <h3>{zh ? '实验功能' : 'Experiments'}</h3>
      </header>
      <PetSettings zh={zh} />
      <div className="bot-lab-hero" data-enabled={!!settings?.enabled}>
        <div className="bot-lab-copy">
          <h4>{zh ? '大狗 Bot' : 'BigDog Bot'}</h4>
          <p>
            {zh
              ? '把对话里的事项收进待办，在同一个工作区继续协作。'
              : 'Turn conversations into tasks and carry the work forward in your workspace.'}
          </p>
          <div className="bot-lab-actions">
            <button
              type="button"
              className="set-switch bot-toggle"
              role="switch"
              aria-label={zh ? '大狗 Bot' : 'BigDog Bot'}
              aria-checked={!!settings?.enabled}
              disabled={!settings || busy}
              onClick={() => void configure({ enabled: !settings?.enabled })}
            />
            <span className="bot-toggle-state">
              {!settings
                ? zh
                  ? '读取中…'
                  : 'Loading…'
                : settings.enabled
                  ? zh
                    ? '已启用'
                    : 'Enabled'
                  : zh
                    ? '已关闭'
                    : 'Off'}
            </span>
            {settings?.enabled && (
              <button type="button" className="bot-enter" onClick={onOpen}>
                {zh ? '打开 Bot 主页' : 'Open bot home'} <ArrowRight16Regular aria-hidden="true" />
              </button>
            )}
          </div>
        </div>
        <div className="bot-lab-art" aria-hidden="true">
          <DogIllustration scene="welcome" className="bot-lab-dog" />
        </div>
      </div>
      <article className="bot-connection-card" data-connected={!!settings?.endpoint}>
        <div className="bot-connection-head">
          <span className="bot-connector-symbol">
            <PlugConnected20Regular aria-hidden="true" />
          </span>
          <h4>{zh ? '本机微信托管' : 'Local WeChat hosting'}</h4>
          <button
            type="button"
            className="set-switch bot-toggle"
            role="switch"
            aria-label={zh ? '启用微信接收接口' : 'Enable WeChat receiver'}
            aria-checked={!!settings?.receiving}
            disabled={!settings || busy}
            onClick={() => void configure({ receiving: !settings?.receiving })}
          />
        </div>
        <p className="bot-connection-desc">
          {zh
            ? '接收桥接消息。Windows 还可在本机识别已打开的微信聊天气泡，将新增可见消息记入当前工作区。'
            : 'Receive bridge events. On Windows, the local reader can also record new bubbles from open WeChat conversations in this workspace.'}
        </p>
        {settings?.receiving && (
          <div className="bot-wire">
            <p className="bot-wire-status" data-failed={!!settings.receiveError}>
              <span aria-hidden="true" className="bot-signal" />
              {settings.receiveError ||
                (settings.endpoint
                  ? zh
                    ? 'Webhook 接收端已就绪'
                    : 'Webhook receiver ready'
                  : zh
                    ? '正在启动接收端'
                    : 'Starting receiver')}
            </p>
            {settings.desktopWatch !== undefined && (
              <label className="bot-watch-option">
                <input
                  type="checkbox"
                  checked={settings.desktopWatch}
                  disabled={busy}
                  onChange={(e) => void configure({ desktopWatch: e.target.checked })}
                />
                {zh ? '跟踪可见会话（含本机文字识别）' : 'Watch visible chats with local OCR'}
              </label>
            )}
            {settings.windowFeed && <small>{windowFeedText(settings.windowFeed, zh)}</small>}
            {settings.receiverId && (
              <section
                className="bot-bridge-accounts"
                aria-label={zh ? '微信桥接账号' : 'WeChat bridge accounts'}
              >
                <h5>{zh ? '微信桥接账号' : 'WeChat bridge accounts'}</h5>
                <p>
                  {zh
                    ? '用下方的本机连接凭据接入桥接后，账号会自动出现。要单独绑定，填写桥接工具显示的账号 ID，再把专用凭据粘贴到该工具。'
                    : 'Use the local connection credentials below to register reporting accounts automatically. To bind one account, enter its ID and paste its credentials into your bridge.'}
                </p>
                <form
                  onSubmit={(e) => {
                    e.preventDefault()
                    void changeAccount(accountDraft.trim(), 'bind')
                  }}
                >
                  <input
                    aria-label={zh ? '微信桥接账号 ID' : 'WeChat bridge account ID'}
                    placeholder={zh ? '桥接账号 ID' : 'Bridge account ID'}
                    maxLength={300}
                    autoComplete="off"
                    value={accountDraft}
                    onChange={(e) => setAccountDraft(e.target.value)}
                  />
                  <button
                    type="submit"
                    className="set-btn"
                    disabled={
                      busy || !settings.endpoint || !validWechatAccountId(accountDraft.trim())
                    }
                  >
                    {zh ? '绑定并复制凭据' : 'Bind and copy credentials'}
                  </button>
                </form>
                {settings.boundAccounts.map(({ accountId, status }) => (
                  <div
                    className="bot-bridge-account"
                    key={accountId}
                    role="group"
                    aria-label={accountId}
                  >
                    <span className="bot-bridge-id">{accountId}</span>
                    <span className="bot-bridge-state" data-state={status} role="status">
                      {bridgeState[status]}
                    </span>
                    <button
                      type="button"
                      className="set-btn"
                      disabled={busy || !settings.endpoint}
                      onClick={() => void copyConnection(accountId)}
                    >
                      {copied === accountId
                        ? zh
                          ? '已复制'
                          : 'Copied'
                        : zh
                          ? '复制专用凭据'
                          : 'Copy account credentials'}
                    </button>
                    <button
                      type="button"
                      className="set-btn"
                      disabled={busy}
                      onClick={() => void changeAccount(accountId, 'unbind')}
                    >
                      {zh ? '解除绑定' : 'Unbind'}
                    </button>
                  </div>
                ))}
              </section>
            )}
            {settings.endpoint && (
              <div className="bot-endpoint">
                <code>{settings.endpoint}</code>
                <button type="button" className="set-btn" onClick={() => void copyConnection()}>
                  {copied === '' ? (
                    <Checkmark16Regular aria-hidden="true" />
                  ) : (
                    <Copy16Regular aria-hidden="true" />
                  )}
                  {copied === ''
                    ? zh
                      ? '已复制'
                      : 'Copied'
                    : zh
                      ? '复制本机连接凭据'
                      : 'Copy local connection credentials'}
                </button>
              </div>
            )}
            {settings.receiveError && (
              <button className="set-btn" onClick={() => void configure({ receiving: true })}>
                {zh ? '重试' : 'Retry'}
              </button>
            )}
          </div>
        )}
      </article>
      {error && <p role="alert">{error}</p>}
    </section>
  )
}

type ChatScope = { botId: string; session: AgentSessionSummary; workspace: WorkspaceDescriptor }
const botSections = [
  { id: 'work', zh: '工作台', en: 'Work', icon: Chat20Regular },
  { id: 'board', zh: '待办看板', en: 'Task board', icon: Board20Regular },
  { id: 'wechat', zh: '微信收件', en: 'WeChat inbox', icon: MailInbox20Regular },
  { id: 'notices', zh: '通知', en: 'Notifications', icon: Alert20Regular },
  { id: 'automations', zh: '自动任务', en: 'Automations', icon: Flash20Regular },
  { id: 'memory', zh: '职责与记忆', en: 'Purpose & memory', icon: BookOpen20Regular },
] as const
type BotSection = (typeof botSections)[number]['id']
const terminal = (i: BotItem) => i.state === 'completed' || i.state === 'dismissed'
const choiceText = {
  self: ['我来做', 'I’ll do it'],
  collaborate: ['一起做', 'Collaborate'],
  delegate: ['交给 Bot', 'Delegate'],
  snooze: ['稍后提醒', 'Remind me'],
  dismiss: ['忽略', 'Dismiss'],
  complete: ['标为完成', 'Mark done'],
}

export function BotHome({
  onClose,
  onModels,
  onWechatSettings,
  noticeOpen,
}: {
  onClose: () => void
  onModels: () => void
  onWechatSettings: () => void
  noticeOpen?: number
}) {
  const { lang } = useI18n(),
    zh = chinese(lang)
  const api = window.bigDogBot!
  const [home, setHome] = useState<HomeData>(),
    [chat, setChat] = useState<ChatScope>()
  const [tab, setTab] = useState<BotSection>('work'),
    [error, setError] = useState(''),
    [busy, setBusy] = useState(false)
  const [addOpen, setAddOpen] = useState(false),
    [title, setTitle] = useState(''),
    [date, setDate] = useState('')
  const [draft, setDraft] = useState<{ purpose: string; memory: string; revision: number }>()
  const [focusId, setFocusId] = useState<string>()
  useEffect(() => {
    if (noticeOpen) setTab('notices')
  }, [noticeOpen])
  const [editing, setEditing] = useState<{
    id: string
    kind: 'collaborate' | 'snooze'
    value: string
  }>()
  const version = useRef(0),
    alive = useRef(true),
    chatEpoch = useRef(0)
  const refresh = useCallback(async () => {
    const n = ++version.current
    try {
      const data = await api.home()
      if (!alive.current || n !== version.current) return
      setHome(data)
      setChat((prior) =>
        prior?.botId === data.id &&
        (prior.session.id === data.session.id ||
          data.items.some((i) => i.sessionId === prior.session.id))
          ? prior
          : { botId: data.id, session: data.session, workspace: data.workspace },
      )
    } catch (e) {
      if (alive.current && n === version.current) setError(errorText(e, zh))
    }
  }, [api, zh])
  useEffect(() => {
    alive.current = true
    const off = api.onChanged(() => void refresh())
    void refresh()
    return () => {
      alive.current = false
      off()
    }
  }, [api, refresh])
  const perform = async (action: () => Promise<unknown>) => {
    if (busy) return
    setBusy(true)
    setError('')
    try {
      await action()
      await refresh()
    } catch (e) {
      if (alive.current) {
        setError(errorText(e, zh))
        await refresh()
      }
    } finally {
      if (alive.current) setBusy(false)
    }
  }
  const openChat = async (item?: BotItem) => {
    if (!home) return
    const n = ++chatEpoch.current
    try {
      const session = await api.session(home.id, item?.id)
      if (alive.current && n === chatEpoch.current) {
        setChat({ botId: home.id, workspace: home.workspace, session })
        setTab('work')
      }
    } catch (e) {
      if (alive.current) setError(errorText(e, zh))
    }
  }
  const decide = (item: BotItem, choice: BotChoice, value = '') =>
    perform(async () => {
      if (!home) return
      const result = await api.decide({
        botId: home.id,
        itemId: item.id,
        revision: item.revision,
        requestId: crypto.randomUUID(),
        choice,
        ...(choice === 'snooze' ? { remindAt: new Date(value).getTime() } : {}),
        ...(choice === 'collaborate' ? { instructions: value } : {}),
      })
      setEditing(undefined)
      const waiting = item.attachments.some((a) => a.supported !== false && !a.ready)
      if (!waiting && result.sessionId && (choice === 'delegate' || choice === 'collaborate'))
        await openChat(result)
    })
  const [selectedNotice, setSelectedNotice] = useState<string>()
  const draftRequest = useRef<{ signature: string; id: string } | null>(null)
  const showItem = (id: string) => {
    setFocusId(id)
    setTab('board')
  }
  const renderItem = (item: BotItem) => {
    const choices = botChoices(item)
    const status = botItemStatus(item, zh)
    return (
      <article className="bot-item" key={item.id} data-item={item.id}>
        <strong>{item.title}</strong>
        {item.source === 'wechat' && (
          <small>
            {item.observedBy ? (zh ? '微信桌面' : 'WeChat desktop') : item.account} ·{' '}
            {item.conversation}
          </small>
        )}
        {item.attachments.map((a, n) => (
          <small key={n} className="bot-source-file">
            <span>
              {a.name} ·{' '}
              {a.supported === false
                ? zh
                  ? '已记录文件名'
                  : 'File name only'
                : a.ready
                  ? zh
                    ? '原件已核验'
                    : 'File verified'
                  : zh
                    ? '待补文件'
                    : 'File pending'}
            </span>
            {!a.ready && a.sourceId && home && attachmentFileType(a.name) && (
              <button
                disabled={busy}
                onClick={() => void perform(() => api.attachFile(home.id, item.id, a.sourceId!))}
              >
                {zh ? '匹配本地原件' : 'Choose local file'}
              </button>
            )}
          </small>
        ))}
        {item.details !== item.title && (
          <details>
            <summary>{zh ? '来源与补充' : 'Source and updates'}</summary>
            <p>{item.details}</p>
          </details>
        )}
        {item.remindAt && <small>{new Date(item.remindAt).toLocaleString(lang)}</small>}
        {status && <small className="bot-item-status">{status}</small>}
        {item.question && <p className="bot-task-question">{item.question}</p>}
        {!!item.savedFiles?.length && (
          <div className="bot-file-receipt">
            <small>
              <Checkmark16Regular aria-hidden="true" />
              {zh ? '已保存' : 'Saved'}
            </small>
            {item.savedFiles.map((file, index) =>
              home && item.taskState === 'completed' && !item.pendingFiles?.length ? (
                <button
                  key={index}
                  type="button"
                  disabled={busy}
                  aria-label={(zh ? '打开 ' : 'Open ') + file}
                  onClick={() =>
                    void perform(() => api.openResult(home.id, item.id, item.revision, index))
                  }
                >
                  <Document16Regular aria-hidden="true" />
                  {file}
                  <ArrowRight16Regular aria-hidden="true" />
                </button>
              ) : (
                <span key={index}>{file}</span>
              ),
            )}
          </div>
        )}
        {!!item.pendingFiles?.length && (
          <small className="bot-file-receipt">
            {zh ? '保存待核对' : 'Save unverified'} · {item.pendingFiles.join('、')}
          </small>
        )}
        <div className="bot-actions">
          {item.sessionId && item.reason !== 'waiting_attachment' && (
            <button onClick={() => void openChat(item)}>
              {zh ? '打开任务会话' : 'Open task chat'}
            </button>
          )}
          {choices.map((c) => (
            <button
              key={c}
              data-choice={c}
              disabled={busy}
              onClick={() =>
                c === 'collaborate' || c === 'snooze'
                  ? setEditing({ id: item.id, kind: c, value: '' })
                  : void decide(item, c)
              }
            >
              {choiceText[c][zh ? 0 : 1]}
            </button>
          ))}
        </div>
        {editing?.id === item.id && (
          <form
            className="bot-form"
            onSubmit={(e) => {
              e.preventDefault()
              void decide(item, editing.kind, editing.value)
            }}
          >
            <label>
              {editing.kind === 'snooze'
                ? zh
                  ? '提醒时间'
                  : 'Remind at'
                : zh
                  ? '把哪部分交给 Bot？'
                  : 'Which part should the bot take?'}
              <input
                type={editing.kind === 'snooze' ? 'datetime-local' : 'text'}
                required
                value={editing.value}
                maxLength={4000}
                onChange={(e) => setEditing({ ...editing, value: e.target.value })}
              />
            </label>
            <div className="bot-actions">
              <button disabled={busy}>{zh ? '确定' : 'Confirm'}</button>
              <button type="button" onClick={() => setEditing(undefined)}>
                {zh ? '取消' : 'Cancel'}
              </button>
            </div>
          </form>
        )}
      </article>
    )
  }
  const now = Date.now(),
    items = home?.items ?? []
  const attention = (i: BotItem) => botLane(i, now) === 'attention'
  const groups = [
    { label: zh ? '需要你' : 'Needs you', rows: items.filter(attention) },
    {
      label: zh ? '进行中' : 'In progress',
      rows: items.filter((i) => botLane(i, now) === 'active'),
    },
    {
      label: zh ? '计划提醒' : 'Reminders',
      rows: items.filter((i) => botLane(i, now) === 'scheduled'),
    },
  ]
  const incoming =
    chat?.session.id === home?.session.id
      ? (items.find((i) => i.id === selectedNotice && i.source === 'wechat' && attention(i)) ??
        items.find((i) => i.source === 'wechat' && attention(i)))
      : undefined
  const latestResult = items.find(
    (i) => i.state === 'completed' && (i.taskId || i.reason === 'daily_digest'),
  )
  const composer = addOpen && home && (
    <form
      className="bot-form"
      onSubmit={(e) => {
        e.preventDefault()
        void perform(async () => {
          const signature = JSON.stringify([home.id, title, date])
          if (draftRequest.current?.signature !== signature)
            draftRequest.current = { signature, id: crypto.randomUUID() }
          await api.add({
            botId: home.id,
            requestId: draftRequest.current.id,
            title,
            ...(date ? { remindAt: new Date(date).getTime() } : {}),
          })
          draftRequest.current = null
          setTitle('')
          setDate('')
          setAddOpen(false)
        })
      }}
    >
      <label>
        {zh ? '事项' : 'Task'}
        <input
          autoFocus
          required
          value={title}
          maxLength={4000}
          onChange={(e) => setTitle(e.target.value)}
        />
      </label>
      <label>
        {zh ? '提醒时间（可选）' : 'Reminder (optional)'}
        <input type="datetime-local" value={date} onChange={(e) => setDate(e.target.value)} />
      </label>
      <button disabled={busy || !title.trim()}>{zh ? '添加' : 'Add'}</button>
    </form>
  )
  return (
    <main className="bot-home" data-section={tab}>
      <header className="bot-titlebar">
        <div className="bot-brand">
          <span className="bot-brand-mark">
            <img src={avatar} alt="" />
          </span>
          <div className="bot-brand-copy">
            <h1>{zh ? '大狗 Bot' : 'BigDog Bot'}</h1>
            {home?.workspace.name && (
              <small>
                <Folder16Regular aria-hidden="true" />
                {home.workspace.name}
              </small>
            )}
          </div>
        </div>
        <nav aria-label={zh ? 'Bot 导航' : 'Bot navigation'}>
          {botSections.map((section) => {
            const Icon = section.icon
            return (
              <button
                key={section.id}
                type="button"
                aria-pressed={tab === section.id}
                onClick={() => {
                  if (section.id === 'board') setFocusId(undefined)
                  if (section.id === 'memory') setDraft(home?.profile)
                  setTab(section.id)
                }}
              >
                <Icon aria-hidden="true" />
                <span>{zh ? section.zh : section.en}</span>
                {section.id === 'notices' && !!home?.unreadNotices && (
                  <span className="bot-unread-count" key={home.unreadNotices}>
                    {home.unreadNotices}
                  </span>
                )}
              </button>
            )
          })}
        </nav>
      </header>
      {error && (
        <div className="bot-error" role="alert">
          {error}
          <button
            onClick={() => {
              setError('')
              void refresh()
            }}
          >
            {zh ? '刷新' : 'Refresh'}
          </button>
        </div>
      )}
      {tab === 'board' && home && (
        <BotTodoBoard
          key={home.id}
          items={home.items}
          zh={zh}
          renderItem={renderItem}
          composer={composer}
          onNew={() => setAddOpen(!addOpen)}
          focusId={focusId}
        />
      )}
      {tab === 'notices' && home && (
        <BotNotices key={home.id} api={api} bot={home.id} zh={zh} onItem={showItem} />
      )}
      {tab === 'wechat' && home && (
        <BotWechatInbox
          key={home.id}
          api={api}
          bot={home.id}
          zh={zh}
          onSettings={onWechatSettings}
          onItem={showItem}
        />
      )}
      {tab === 'automations' && home && (
        <BotAutomations home={home} zh={zh} busy={busy} perform={perform} />
      )}
      {tab === 'memory' && home && draft ? (
        <form
          className="bot-profile bot-form"
          onSubmit={(e) => {
            e.preventDefault()
            void perform(async () =>
              setDraft(
                await api.profile({
                  botId: home.id,
                  purpose: draft.purpose,
                  memory: draft.memory,
                  revision: draft.revision,
                }),
              ),
            )
          }}
        >
          <label>
            {zh ? '长期职责' : 'Purpose'}
            <textarea
              maxLength={2000}
              value={draft.purpose}
              onChange={(e) => setDraft({ ...draft, purpose: e.target.value })}
            />
          </label>
          <label>
            {zh ? '工作区记忆' : 'Workspace memory'}
            <textarea
              maxLength={8000}
              value={draft.memory}
              onChange={(e) => setDraft({ ...draft, memory: e.target.value })}
            />
          </label>
          <div className="bot-actions">
            <button disabled={busy}>{zh ? '保存' : 'Save'}</button>
            {home.profile.canUndo && (
              <button
                type="button"
                disabled={busy}
                onClick={() =>
                  void perform(async () =>
                    setDraft(await api.undoProfile(home.id, home.profile.revision)),
                  )
                }
              >
                {zh ? '撤销上次保存' : 'Undo last save'}
              </button>
            )}
            {home.profile.revision !== draft.revision && (
              <button type="button" onClick={() => setDraft(home.profile)}>
                {zh ? '载入最新版本' : 'Load current version'}
              </button>
            )}
          </div>
        </form>
      ) : (
        tab === 'work' && (
          <div className="bot-columns">
            <section className="bot-conversation">
              {incoming && (
                <section className="bot-incoming" aria-live="polite" data-testid="bot-incoming">
                  <h2>
                    {incoming.reason === 'waiting_attachment'
                      ? zh
                        ? '已接单，等待原件'
                        : 'Assigned, waiting for files'
                      : incoming.state === 'working'
                        ? zh
                          ? '办公任务需要你确认'
                          : 'Your input is needed'
                        : incoming.reason === 'source_updated'
                          ? zh
                            ? '收件有更新'
                            : 'New task information'
                          : zh
                            ? '这项工作你想怎么做？'
                            : 'How would you like to handle this?'}
                  </h2>
                  {renderItem(incoming)}
                </section>
              )}
              {!incoming && latestResult && home?.session.id === chat?.session.id && (
                <details className="bot-result">
                  <summary>
                    {zh ? '最近交付' : 'Latest result'} · {latestResult.title}
                    {!!latestResult.savedFiles?.length && (
                      <span className="bot-result-count">
                        <Checkmark16Regular aria-hidden="true" />
                        {zh
                          ? '已保存 ' + latestResult.savedFiles.length + ' 份文件'
                          : latestResult.savedFiles.length + ' saved'}
                      </span>
                    )}
                  </summary>
                  {renderItem(latestResult)}
                </details>
              )}
              {chat && home && chat.session.id !== home.session.id && (
                <div className="bot-thread">
                  <button onClick={() => void openChat()}>{zh ? '返回主聊天' : 'Home chat'}</button>
                  <strong>{chat.session.title}</strong>
                </div>
              )}
              {chat ? (
                <WorkspaceChat
                  key={chat.session.id}
                  botChat={chat}
                  presentation="home"
                  onClose={onClose}
                  onOpenModelSettings={onModels}
                />
              ) : (
                <p>{zh ? '正在打开主聊天…' : 'Opening home chat…'}</p>
              )}
            </section>
            <aside className="bot-board">
              <div className="bot-board-title">
                <h2>
                  <ClipboardTask20Regular aria-hidden="true" />
                  {zh ? '待办清单' : 'Tasks'}
                </h2>
                <button onClick={() => setAddOpen(!addOpen)} disabled={!home}>
                  <Add16Regular aria-hidden="true" />
                  {zh ? '新建待办' : 'New task'}
                </button>
              </div>
              {composer}
              {groups.map(
                (g) =>
                  g.rows.length > 0 && (
                    <section key={g.label}>
                      <h3>
                        {g.label} <small>{g.rows.length}</small>
                      </h3>
                      {g.rows.map((item) =>
                        item.source === 'wechat' &&
                        attention(item) &&
                        home?.session.id === chat?.session.id ? (
                          <button
                            type="button"
                            key={item.id}
                            className="bot-notice-link"
                            onClick={() => {
                              setSelectedNotice(item.id)
                              document
                                .querySelector('.bot-incoming')
                                ?.scrollIntoView({ block: 'nearest' })
                            }}
                          >
                            {item.title}
                          </button>
                        ) : (
                          renderItem(item)
                        ),
                      )}
                    </section>
                  ),
              )}
              {home && !items.length && (
                <div className="bot-rail-empty">
                  <ClipboardTask20Regular aria-hidden="true" />
                  <p className="bot-empty">{zh ? '暂无待办' : 'No tasks yet'}</p>
                </div>
              )}
              {items.some(terminal) && (
                <details>
                  <summary>
                    {zh ? '已结束' : 'Closed'} · {items.filter(terminal).length}
                  </summary>
                  {items.filter(terminal).map(renderItem)}
                </details>
              )}
            </aside>
          </div>
        )
      )}
    </main>
  )
}

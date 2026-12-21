import './mobile-pairing.css'
import { useCallback, useEffect, useRef, useState } from 'react'
import {
  ArrowClockwise16Regular,
  ArrowDownload16Regular,
  BookInformation20Regular,
  Copy16Regular,
  Phone20Regular,
  QrCode20Regular,
} from '@fluentui/react-icons'
import { useI18n } from '../locale'
import { settingsCopy } from '../settings-copy'
import {
  LOCAL_REMOTE_PORT,
  type RemoteAdminError,
  type RemoteAdminStatus,
  type RemoteLaunchInput,
  type RemoteRoute,
} from '../../../shared/mobile-host-api'

type LaunchDraft = Required<RemoteLaunchInput>
const initialDraft: LaunchDraft = {
  mode: 'external',
  lanAddress: '',
  autoStart: false,
  transport: 'auto',
  serverUrl: '',
  account: '',
  password: '',
}

const routeLabels: Record<RemoteRoute, [string, string]> = {
  lan: ['局域网直连', 'LAN'],
  p2p: ['P2P 直连', 'P2P'],
  turn: ['TURN 中继', 'TURN'],
  relay: ['服务器转发', 'Server relay'],
}

const remoteErrors: Record<RemoteAdminError, [string, string]> = {
  REMOTE_LOGIN_REQUIRED: [
    '请检查自部署服务的登录信息，或选择同一 Wi-Fi 直连。',
    'Check the self-hosted credentials or use the same Wi-Fi.',
  ],
  REMOTE_WIFI_UNAVAILABLE: [
    '未找到可用的局域网地址。请检查电脑的 Wi-Fi 或网线并刷新。',
    'No LAN address available. Connect to a network and refresh.',
  ],
  REMOTE_CONFIG_INVALID: [
    '请检查 Remote 地址和配置。首次授权需要账号及至少 12 位的密码。',
    'Check the Remote address and settings. First-time authorization requires an account and a password of at least 12 characters.',
  ],
  REMOTE_SETTINGS_UNAVAILABLE: [
    '无法读取或保存凭据。请检查本机系统密钥库。',
    'The system credential store could not read or save the settings.',
  ],
  REMOTE_PORT_IN_USE: [
    `端口 ${LOCAL_REMOTE_PORT} 或启动配置中的端口已被占用。`,
    `Port ${LOCAL_REMOTE_PORT} or a port specified in the startup configuration is in use.`,
  ],
  REMOTE_AUTH_REQUIRED: [
    '此电脑尚未获得授权。请填写 Remote 账号和密码后重试。',
    'Enter the Remote account and password to authorize this desktop.',
  ],
  REMOTE_AUTH_FAILED: [
    'Remote 授权失败。请核对账号和密码。',
    'Remote authorization failed. Check the account and password.',
  ],
  REMOTE_UNAVAILABLE: [
    '无法连接 Remote。请检查服务是否运行、地址和网络是否可用。',
    'Remote could not be reached. Check the service, address, and network.',
  ],
  REMOTE_DISABLED: ['请先启动 Remote。', 'Start Remote first.'],
  REMOTE_DISCONNECTED: [
    'Remote 连接已断开，请在连接恢复后重新生成。',
    'Remote disconnected. Create a new invitation once it reconnects.',
  ],
  REMOTE_ENV_MANAGED: [
    '当前连接由启动参数管理。',
    'This connection is managed by the startup configuration.',
  ],
}

function remoteErrorText(reason: unknown, zh: boolean, fallback: string) {
  const code = /\b(REMOTE_[A-Z_]+)\b/.exec(String(reason))?.[1] as RemoteAdminError | undefined
  return (code && remoteErrors[code]?.[zh ? 0 : 1]) || fallback
}

function toDraft(settings: RemoteAdminStatus['settings']): LaunchDraft {
  return {
    mode: settings.mode,
    lanAddress: settings.lanAddress ?? '',
    autoStart: settings.autoStart,
    transport: settings.transport,
    serverUrl: settings.serverUrl,
    account: settings.account,
    password: '',
  }
}

export function RemotePanel() {
  const { lang } = useI18n(),
    zh = lang.startsWith('zh'),
    copy = settingsCopy(lang)
  const [status, setStatus] = useState<RemoteAdminStatus>()
  const [draft, setDraft] = useState(initialDraft)
  const [invite, setInvite] = useState<{ code: string; expiresAt: number; qrDataUrl?: string }>()
  const [editing, setEditing] = useState(false)
  const pendingPair = useRef(false)
  const [lanAddress, setLanAddress] = useState('')
  const [remember, setRemember] = useState<boolean>()
  const [loading, setLoading] = useState(true)
  const [busy, setBusy] = useState<string | null>(null)
  const [error, setError] = useState('')
  const [notice, setNotice] = useState('')
  const [now, setNow] = useState(Date.now)
  const alive = useRef(true),
    lock = useRef(false),
    hydrated = useRef(false),
    revision = useRef(0)
  const refresh = useCallback(async () => {
    const running = ++revision.current
    setLoading(true)
    setError('')
    try {
      const next = await window.aiOfficeRemote.status()
      if (alive.current && revision.current === running) {
        setStatus(next)
        if (!hydrated.current) {
          setDraft(toDraft(next.settings))
          hydrated.current = true
        }
      }
    } catch {
      if (alive.current)
        setError(
          zh ? '无法读取连接状态，请重试。' : 'Could not read connection status. Please retry.',
        )
    } finally {
      if (alive.current) setLoading(false)
    }
  }, [zh])
  useEffect(() => {
    alive.current = true
    void refresh()
    return () => {
      alive.current = false
    }
  }, [refresh])
  useEffect(() => {
    if (!invite) return
    setNow(Date.now())
    const timer = setInterval(() => setNow(Date.now()), 1000)
    return () => clearInterval(timer)
  }, [invite])
  useEffect(() => {
    if (loading) return
    let disposed = false,
      pending = false
    const timer = setInterval(async () => {
      if (pending || lock.current) return
      pending = true
      const running = revision.current
      try {
        const next = await window.aiOfficeRemote.status()
        if (!disposed && revision.current === running) {
          setStatus(next)
          if (!hydrated.current) {
            setDraft(toDraft(next.settings))
            hydrated.current = true
          }
        }
      } catch {
        /* Keep the invite usable through a transient status failure. */
      } finally {
        pending = false
      }
    }, 3000)
    return () => {
      disposed = true
      clearInterval(timer)
    }
  }, [loading])
  const run = async (id: string, action: () => Promise<void>, failure: string) => {
    if (lock.current) return
    ++revision.current
    lock.current = true
    setBusy(id)
    setError('')
    setNotice('')
    try {
      await action()
    } catch (reason) {
      if (alive.current) setError(remoteErrorText(reason, zh, failure))
    } finally {
      lock.current = false
      if (alive.current) setBusy(null)
    }
  }
  const expired = !!invite && (now >= invite.expiresAt || status?.invitationState === 'expired')
  const consumed = !!invite && status?.invitationState === 'used'
  const loopbackInvite =
    status?.serverUrl &&
    ['localhost', '127.0.0.1', '10.0.2.2'].includes(new URL(status.serverUrl).hostname)
  const busyWithConnection = status?.phase === 'starting' || status?.phase === 'stopping'
  const disabled = !status || loading || !!busy || busyWithConnection
  const statusText = !status
    ? ''
    : status.phase === 'starting'
      ? zh
        ? '正在启动 Remote…'
        : 'Starting Remote…'
      : status.phase === 'stopping'
        ? zh
          ? '正在停止 Remote…'
          : 'Stopping Remote…'
        : status.online
          ? zh
            ? 'Remote 已连接'
            : 'Remote connected'
          : status.enabled
            ? status.serverUrl
              ? zh
                ? '正在连接 Remote…'
                : 'Connecting to Remote…'
              : zh
                ? '本机联调网关已启动'
                : 'Local development gateway running'
            : zh
              ? 'Remote 已停止'
              : 'Remote stopped'
  const configurationError = status?.error ? remoteErrors[status.error][zh ? 0 : 1] : ''
  const issue = async () => {
    const next = await window.aiOfficeRemote.invite()
    if (!alive.current) return
    setInvite(next)
    setStatus((previous) => previous && { ...previous, invitationState: 'ready' })
    setNow(Date.now())
  }
  const generate = () =>
    run(
      'invite',
      issue,
      zh
        ? '配对码生成失败，请检查服务连接并重试。'
        : 'Could not create an invitation. Check your connection.',
    )
  useEffect(() => {
    if (!pendingPair.current || !status || busy || loading) return
    if (status.error || status.phase === 'stopped') {
      pendingPair.current = false
      return
    }
    if (status.canInvite) {
      pendingPair.current = false
      void generate()
    }
  }, [status, busy, loading])
  const launchSettings = () => {
    const url = draft.serverUrl.trim()
    return { ...draft, serverUrl: url && !url.includes('://') ? 'https://' + url : url }
  }
  const start = (quick?: RemoteLaunchInput) =>
    run(
      'start',
      async () => {
        setInvite(undefined)
        pendingPair.current = false
        const next = await window.aiOfficeRemote.start(
          status?.managedByEnvironment ? undefined : (quick ?? launchSettings()),
        )
        if (!alive.current) return
        setStatus(next)
        if (next.error) return
        setDraft(toDraft(next.settings))
        setEditing(false)
        if (next.canInvite) await issue()
        else pendingPair.current = true
      },
      remoteErrors.REMOTE_UNAVAILABLE[zh ? 0 : 1],
    )
  useEffect(() => {
    if (status?.settings.lanAddress && status.lanAddresses?.includes(status.settings.lanAddress))
      setLanAddress(status.settings.lanAddress)
  }, [status?.settings.lanAddress])
  const wifi = status?.activeMode === 'wifi'
  const local = status?.enabled && !wifi && (loopbackInvite || !status.serverUrl)
  const showForm = !status?.managedByEnvironment && editing
  const launchQuick = (mode: 'wifi') =>
    start({
      mode,
      transport: 'auto',
      autoStart: remember ?? status?.settings.autoStart ?? false,
      lanAddress: mode === 'wifi' ? lanAddress : undefined,
    })
  const readyLabel = wifi
    ? zh
      ? '同一 Wi-Fi 直连'
      : 'Local network'
      : zh
        ? '手机协作'
        : 'Phone connection'
  const seconds = invite ? Math.max(0, Math.ceil((invite.expiresAt - now) / 1000)) : 0
  return (
    <section className="set-remote">
      <div className="remote-summary">
        <div className="remote-symbol" aria-hidden="true">
          <svg
            width="28"
            height="28"
            viewBox="0 0 24 24"
            fill="none"
            stroke="currentColor"
            strokeWidth="1.6"
            strokeLinecap="round"
            strokeLinejoin="round"
          >
            <rect x="13" y="6" width="9" height="15" rx="2" />
            <path d="M16.5 18h2M10 15H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h12M8 15v4m-3 0h5" />
          </svg>
        </div>
        <div>
          <div className="remote-identity">
            <strong>{readyLabel}</strong>
            <span role="status" className={'remote-state' + (status?.online ? ' online' : '')}>
              {loading
                ? copy.loading
                : status?.enabled
                  ? status.online
                    ? zh
                      ? '已就绪'
                      : 'Ready'
                    : statusText
                  : zh
                    ? '未连接'
                    : 'Not connected'}
            </span>
          </div>
          <p className="set-field-desc">
            {local
              ? zh
                ? '仅用于模拟器或已转发端口。'
                : 'Emulators or forwarded ports only.'
              : wifi
                ? zh
                  ? '手机与电脑需要连接同一路由器。无需账号，文件在局域网内传输。'
                  : 'Connect both devices to one network. No sign-in required.'
                  : zh
                    ? '在手机上打开 AI 大狗，扫描二维码并核对电脑名称。'
                    : 'Scan the code with AI BigDog and confirm the computer name.'}
          </p>
          {status?.serverUrl && (
            <small className="set-remote-address">{status.serverUrl}</small>
          )}
          {!!status?.routes.length && (
            <p className="remote-route" role="status">
              {zh ? '当前手机链路' : 'Active phone routes'} ·{' '}
              {status.routes.map((r) => routeLabels[r][zh ? 0 : 1]).join(' / ')}
            </p>
          )}
        </div>
        {!status?.managedByEnvironment && (
          <button
            className="set-btn"
            disabled={disabled}
            onClick={() => {
              if (!editing && draft.mode !== 'local')
                setDraft((old) => ({ ...old, mode: 'external' }))
              setEditing(!editing)
            }}
          >
            {editing ? (zh ? '收起高级设置' : 'Close advanced') : zh ? '高级设置' : 'Advanced'}
          </button>
        )}
      </div>
      {status && !status.managedByEnvironment && !showForm && !status.enabled && (
        <div className="mobile-pair-choices">
            <>
              <div className="mobile-pair-option">
                <div>
                  <strong>
                      {zh
                        ? '同一 Wi-Fi'
                        : 'Same Wi-Fi'}
                  </strong>
                  <p className="set-field-desc">
                      {zh
                        ? '电脑可以接网线，手机连同一路由器即可。无需登录。'
                        : 'Use the same router without signing in.'}
                  </p>
                </div>
                <button
                  className="set-btn primary"
                  disabled={disabled}
                  onClick={() => void launchQuick('wifi')}
                >
                  <QrCode20Regular />
                  {zh ? '生成连接二维码' : 'Show pairing code'}
                </button>
              </div>
              {(status.lanAddresses?.length ?? 0) > 1 && (
                <details className="mobile-pair-adapters">
                  <summary>{zh ? '多网卡？选择局域网地址' : 'Choose a LAN adapter'}</summary>
                  <label className="mobile-pair-preference">
                    {zh ? '局域网地址' : 'LAN address'}
                    <select
                      className="set-input"
                      value={lanAddress}
                      onChange={(e) => setLanAddress(e.target.value)}
                    >
                      <option value="">{zh ? '自动选择' : 'Automatic'}</option>
                      {status.lanAddresses?.map((a) => (
                        <option key={a} value={a}>
                          {a}
                        </option>
                      ))}
                    </select>
                  </label>
                </details>
              )}
              <label className="mobile-pair-preference">
                <input
                  type="checkbox"
                  checked={remember ?? status.settings.autoStart}
                  onChange={(e) => setRemember(e.target.checked)}
                />
                {zh ? '下次启动时自动恢复此连接' : 'Reconnect when BigDog starts'}
              </label>
            </>
        </div>
      )}
      {invite && status?.enabled && (
        <div className="set-remote-invite remote-code">
          {invite.qrDataUrl && !expired && !consumed && (
            <>
              <img
                className={wifi ? 'set-remote-qr wifi-pair-qr' : 'set-remote-qr'}
                src={invite.qrDataUrl}
                alt={zh ? '手机配对二维码' : 'Phone pairing QR code'}
              />
              <p>
                {zh
                  ? '打开手机端，点击「扫描电脑二维码」并核对电脑名称。'
                  : 'Open AI BigDog on your phone and scan this code.'}
              </p>
              <p className="set-field-desc">
                {zh
                  ? '也可粘贴配对码或从相册识别。请只在自己的手机上使用。'
                  : 'Or paste the full pairing code on your phone. No server address or account entry is needed. Share this invitation only with your own phone.'}
              </p>
            </>
          )}
          {!expired &&
            !consumed &&
            (invite.qrDataUrl ? (
              <details>
                <summary>{zh ? '查看完整配对码' : 'Show full pairing code'}</summary>
                <code>{invite.code}</code>
              </details>
            ) : (
              <code>{invite.code}</code>
            ))}
          <p className="set-field-desc" role="status">
            {consumed
              ? zh
                ? '手机已配对，可在手机继续对话、查看任务和文件。'
                : 'Phone paired. Continue conversations and view tasks and files on your phone.'
              : expired
                ? zh
                  ? '配对码已过期，请重新生成。'
                  : 'Invitation expired. Create a new one.'
                : zh
                  ? `一次有效 · 剩余 ${Math.floor(seconds / 60)}:${String(seconds % 60).padStart(2, '0')}`
                  : `Single use, expires at ${new Date(invite.expiresAt).toLocaleTimeString(lang)}.`}
          </p>
          <button
            className="set-btn"
            disabled={expired || consumed || !!busy}
            aria-busy={busy === 'copy'}
            onClick={() =>
              void run(
                'copy',
                async () => {
                  await navigator.clipboard.writeText(invite.code)
                  if (alive.current) setNotice(copy.copied)
                },
                copy.copyFailed,
              )
            }
          >
            <Copy16Regular aria-hidden="true" />
            {notice === copy.copied ? copy.copied : zh ? '复制配对码' : 'Copy invitation'}
          </button>
          {invite.qrDataUrl && (
            <button
              className="set-btn"
              disabled={expired || consumed || !!busy}
              onClick={() =>
                void run(
                  'save-qr',
                  async () => {
                    if (await window.aiOfficeRemote.saveQr())
                      setNotice(
                        zh
                          ? '二维码已保存，可在手机从图片识别。'
                          : 'QR image saved. Open it from your phone.',
                      )
                  },
                  zh ? '二维码未能保存，请重试。' : 'Could not save the QR image. Please retry.',
                )
              }
            >
              <ArrowDownload16Regular aria-hidden="true" />
              {zh ? '保存二维码' : 'Save QR image'}
            </button>
          )}
        </div>
      )}
      {status && showForm && (
        <form
          className="set-remote-form remote-config"
          onSubmit={(event) => {
            event.preventDefault()
            void start()
          }}
        >
          <label className="set-field">
            <span className="set-field-label">{zh ? '连接范围' : 'Remote service'}</span>
            <select
              className="set-input"
              value={draft.mode}
              disabled={disabled}
              onChange={(event) => {
                const mode = event.currentTarget.value as LaunchDraft['mode']
                setDraft((previous) => ({ ...previous, mode }))
              }}
            >
              <option value="external">
                {zh ? '自部署 · HTTPS 服务' : 'Self-hosted HTTPS service'}
              </option>
              <option value="local">
                {zh ? '本机调试 · 仅模拟器' : 'Local development Remote'}
              </option>
            </select>
          </label>
          {draft.mode === 'local' ? (
            <p className="set-field-desc">
              {zh
                ? `在本机启动 Remote，使用端口 ${LOCAL_REMOTE_PORT}，适用于模拟器或已反向转发端口的设备。`
                : `Starts Remote on this computer at port ${LOCAL_REMOTE_PORT} for emulators or devices with a reverse port forward.`}
            </p>
          ) : (
            <>
              <label className="set-field">
                <span className="set-field-label">{zh ? '服务器地址' : 'Server address'}</span>
                <input
                  className="set-input"
                  type="text"
                  inputMode="url"
                  autoComplete="url"
                  onBlur={(e) => {
                    const host = e.currentTarget.value.trim()
                    if (host && !host.includes('://'))
                      setDraft((prev) => ({ ...prev, serverUrl: 'https://' + host }))
                  }}
                  placeholder="https://remote.example.com"
                  value={draft.serverUrl}
                  maxLength={256}
                  required
                  disabled={disabled}
                  onChange={(event) => setDraft({ ...draft, serverUrl: event.currentTarget.value })}
                />
              </label>
              <div className="remote-credentials">
                <label className="set-field">
                  <span className="set-field-label">{zh ? '服务账号' : 'Remote account'}</span>
                  <input
                    className="set-input"
                    placeholder={zh ? '由远程服务管理员提供' : 'Remote service account'}
                    autoComplete="username"
                    value={draft.account}
                    maxLength={254}
                    disabled={disabled}
                    onChange={(event) => setDraft({ ...draft, account: event.currentTarget.value })}
                  />
                </label>
                <label className="set-field">
                  <span className="set-field-label">{zh ? '服务密码' : 'Remote password'}</span>
                  <input
                    className="set-input"
                    type="password"
                    autoComplete="current-password"
                    placeholder={
                      status.settings.hasPassword &&
                      draft.serverUrl.trim() === status.settings.serverUrl &&
                      draft.account.trim() === status.settings.account
                        ? zh
                          ? '使用已保存的密码'
                          : 'Use saved password'
                        : zh
                          ? '首次授权时填写'
                          : 'Required for first-time authorization'
                    }
                    value={draft.password}
                    maxLength={1024}
                    disabled={disabled}
                    onChange={(event) =>
                      setDraft({ ...draft, password: event.currentTarget.value })
                    }
                  />
                </label>
              </div>
            </>
          )}
          <label className="set-field">
            <span className="set-field-label">{zh ? '传输方式' : 'Connection path'}</span>
            <select
              className="set-input"
              value={draft.transport}
              disabled={disabled}
              onChange={(event) => {
                const transport = event.currentTarget.value as LaunchDraft['transport']
                setDraft((previous) => ({ ...previous, transport }))
              }}
            >
              <option value="auto">{zh ? '自动 · 优先直连' : 'Automatic'}</option>
              <option value="relay">{zh ? '仅加密中继 · 受限网络' : 'Server relay'}</option>
            </select>
          </label>
          <p className="set-field-desc">
            {zh
              ? '直连失败时自动切换至加密中继。网络受限时可选择“仅加密中继”。'
              : 'Automatic mode tries LAN or P2P, then TURN, then encrypted server relay.'}
          </p>
          <div className="set-field remote-autostart">
            <span className="set-field-label">
              {zh ? '下次启动大狗时自动连接' : 'Start Remote with BigDog'}
            </span>
            <button
              type="button"
              className="set-switch"
              role="switch"
              aria-label={zh ? '下次启动大狗时自动连接' : 'Start Remote with BigDog'}
              aria-checked={draft.autoStart}
              disabled={disabled}
              onClick={() =>
                setDraft((previous) => ({ ...previous, autoStart: !previous.autoStart }))
              }
            />
          </div>
          <div className="set-about-actions remote-actions">
            <button
              type="button"
              className="set-btn"
              disabled={disabled}
              onClick={() =>
                void run(
                  'save',
                  async () => {
                    const next = await window.aiOfficeRemote.save(launchSettings())
                    if (!alive.current) return
                    setStatus(next)
                    if (!next.error) {
                      setDraft(toDraft(next.settings))
                      setNotice(zh ? '已保存 Remote 设置。' : 'Remote settings saved.')
                    }
                  },
                  zh
                    ? '无法保存 Remote 设置，请重试。'
                    : 'Could not save the Remote settings. Please retry.',
                )
              }
            >
              {zh ? '保存设置' : 'Save settings'}
            </button>
            <button
              type="submit"
              className="set-btn primary"
              aria-label={zh ? '启动并生成二维码' : 'Save and start'}
              disabled={disabled}
            >
              {busy !== 'start' && !busyWithConnection && <QrCode20Regular aria-hidden="true" />}
              {busy === 'start' || busyWithConnection
                ? copy.working
                : zh
                  ? '启动并生成二维码'
                  : 'Save and start'}
            </button>
          </div>
        </form>
      )}
      {status?.managedByEnvironment && (
        <p className="set-field-desc">{remoteErrors.REMOTE_ENV_MANAGED[zh ? 0 : 1]}</p>
      )}
      <div className="set-about-actions remote-secondary">
        {status?.managedByEnvironment && !status.enabled && (
          <button className="set-btn" disabled={disabled} onClick={() => void start()}>
            {zh ? '重新连接' : 'Reconnect'}
          </button>
        )}
        {status?.enabled && (
          <button
            className="set-btn danger"
            disabled={disabled}
            onClick={() =>
              void run(
                'stop',
                async () => {
                  pendingPair.current = false
                  const next = await window.aiOfficeRemote.stop()
                  if (alive.current) {
                    setInvite(undefined)
                    setStatus(next)
                  }
                },
                zh ? 'Remote 未能停止，请重试。' : 'Remote could not stop. Please retry.',
              )
            }
          >
            {zh ? '停止连接' : 'Stop connection'}
          </button>
        )}
        <button
          className={status?.canInvite && !invite ? 'set-btn primary' : 'set-btn'}
          hidden={!status?.enabled}
          disabled={!status?.canInvite || disabled}
          aria-busy={busy === 'invite'}
          aria-label={zh ? '生成手机配对码' : 'Create pairing invitation'}
          onClick={() => {
            pendingPair.current = false
            void generate()
          }}
        >
          {busy === 'invite'
            ? copy.working
            : invite
              ? zh
                ? '重新生成二维码'
                : 'New QR code'
              : zh
                ? '生成手机配对码'
                : 'Create pairing invitation'}
        </button>
        <button
          className="set-btn"
          disabled={loading || !!busy}
          aria-busy={loading}
          onClick={() => void refresh()}
        >
          {!loading && <ArrowClockwise16Regular aria-hidden="true" />}
          {loading ? copy.loading : zh ? '刷新状态' : 'Refresh status'}
        </button>
        {showForm && (
          <button
            className="set-btn"
            disabled={!!busy}
            onClick={() =>
              void run(
                'guide',
                () => window.aiOffice.openRemoteGuide(),
                zh ? '无法打开说明，请稍后重试。' : 'Could not open the guide. Please retry.',
              )
            }
          >
            <BookInformation20Regular aria-hidden="true" />
            {zh ? '配置说明' : 'Setup guide'}
          </button>
        )}
      </div>
      {(error || (!busy && configurationError)) && (
        <p className="set-runtime-error" role="alert">
          {error || configurationError}
        </p>
      )}
      {notice && (
        <p className="set-field-desc" role="status">
          {notice}
        </p>
      )}
      <h4 className="set-pane-subtitle">{zh ? '已授权手机' : 'Authorized phones'}</h4>
      {status && status.devices.length === 0 && (
        <p className="set-field-desc remote-empty">
          <Phone20Regular aria-hidden="true" />
          {zh ? '尚未配对手机。' : 'No phones paired yet.'}
        </p>
      )}
      {status?.devices.map((device) => (
        <div key={device.id} className="set-field remote-device-row">
          <Phone20Regular aria-hidden="true" />
          <div className="set-field-stack set-remote-device">
            <span>{device.name}</span>
            <span className="set-field-desc">
              {device.revoked
                ? zh
                  ? '已撤销'
                  : 'Revoked'
                : `${zh ? '最近连接：' : 'Last seen: '}${new Date(device.lastSeen).toLocaleString(lang)}`}
            </span>
          </div>
          <button
            className="set-btn"
            disabled={device.revoked || !!busy || loading}
            aria-busy={busy === device.id}
            onClick={() => {
              if (
                lock.current ||
                !window.confirm(
                  zh
                    ? '撤销这台手机的连接授权？已接收的任务可在本机任务中停止。'
                    : 'Revoke this phone? Accepted tasks can be stopped in the local task list.',
                )
              )
                return
              void run(
                device.id,
                async () => {
                  await window.aiOfficeRemote.revoke(device.id)
                  await refresh()
                  if (alive.current)
                    setNotice(zh ? '已撤销手机授权。' : 'Phone authorization revoked.')
                },
                zh ? '撤销未完成，请重试。' : 'Revocation failed. Please retry.',
              )
            }}
          >
            {busy === device.id ? copy.working : zh ? '撤销' : 'Revoke'}
          </button>
        </div>
      ))}
    </section>
  )
}

import { mcpLaunch, type McpLaunch } from '@genoffice/cli/mcp-launch'
import { useCallback, useEffect, useRef, useState } from 'react'
import { useI18n, type TFunc } from './locale'
import { settingsCopy } from './settings-copy'
import { ModelUsagePanel } from './settings/ModelUsagePanel'
import { McpServerSection } from './McpServerSection'
import { AgentQuickSetup, setupSummary, type SetupChoice } from './AgentQuickSetup'
import type {
  AgentId,
  AgentTarget,
  IntegrationsStatus,
  SetupMode,
  McpTarget,
  FeaturedAgentId,
  SkillInstallState,
} from '../../shared/integrations-api'

// ── Settings → Integrations ─────────────────────────────────
// Named actions configure the bundled CLI and a fixed skill destination.
// The manual section keeps separate directory, ZIP and replacement controls.

type AgentRow = AgentTarget & { state: SkillInstallState }

/** what the confirm block under a row is about */
interface Pending {
  kind: 'install' | 'uninstall'
  path: string
  /** extra warning line (overwriting edits, replacing a foreign SKILL.md) */
  note?: string
  target: { agentId: AgentId } | { dir: string }
  /** row the block renders under; the custom-folder install has none */
  agentId?: AgentId
}

/** some detected assistant holds an older copy of the skill than the bundled one */
export const skillUpdateDue = (s: IntegrationsStatus): boolean =>
  s.agents.some((a) => a.state.older === true)

const EXAMPLE_KEYS = ['intgExample1', 'intgExample2', 'intgExample3'] as const

export { mcpLaunch, type McpLaunch }

const shellWord = (w: string) => (/\s/.test(w) ? `"${w}"` : w)

/** `-e` is variadic in `claude mcp add`, so it goes before `--transport`, never right before the name. */
export function mcpClaudeCommand(launch: McpLaunch): string {
  const env = Object.entries(launch.env ?? {}).map(([k, v]) => `-e ${k}=${v} `)
  const words = [launch.command, ...launch.args].map(shellWord).join(' ')
  return `claude mcp add ${env.join('')}--transport stdio --scope user bigdogoffice -- ${words}`
}

export function mcpConfigJson(launch: McpLaunch): string {
  const json = JSON.stringify({ mcpServers: { bigdogoffice: launch } }, null, 2)
  return json.replace(/"args": \[[^\]]*\]/, `"args": ${JSON.stringify(launch.args)}`)
}

const api = () => window.aiOfficeIntegrations

export function IntegrationsPane({
  t,
  onStatus,
}: {
  t: TFunc
  onStatus?: (s: IntegrationsStatus) => void
}) {
  const { lang } = useI18n()
  const copyText = settingsCopy(lang)
  const [status, setStatus] = useState<IntegrationsStatus | null>(null)
  const [pending, setPending] = useState<Pending | null>(null)
  const [busy, setBusy] = useState(false)
  const [running, setRunning] = useState<SetupChoice | null>(null)
  const [pathVerified, setPathVerified] = useState(false)
  const [mode, setMode] = useState<SetupMode>('skill')
  const [orcaMcp, setOrcaMcp] = useState<McpTarget>()
  const orcaRequest = useRef(0)
  const queryOrcaMcp = async () => {
    const index = ++orcaRequest.current
    try {
      const row = await api().checkOrcaMcp()
      if (index === orcaRequest.current) setOrcaMcp(row)
    } catch {
      if (index === orcaRequest.current) setOrcaMcp(undefined)
    }
  }
  const management = useRef<HTMLElement>(null)
  const [managementOpen, setManagementOpen] = useState(false)
  const [batch, setBatch] = useState<AgentRow[] | null>(null)
  const [feedback, setFeedback] = useState<{ text: string; error: boolean } | null>(null)
  const zh = lang.startsWith('zh')
  const say = (cn: string, en: string) => (zh ? cn : en)
  /** one-line outcome shown until the next action: installed hint, saved zip path, copied */
  const [notice, setNotice] = useState<{
    agentId?: AgentId
    legacy?: boolean
    text: string
  } | null>(null)
  const [copied, setCopied] = useState<string | null>(null)
  const [mcpOpen, setMcpOpen] = useState(false)
  const [loadError, setLoadError] = useState(false)
  const [copyError, setCopyError] = useState(false)
  const [copying, setCopying] = useState<string | null>(null)
  const lock = useRef(false),
    copyLock = useRef(false)
  const statusListener = useRef(onStatus)
  statusListener.current = onStatus

  const refresh = useCallback(async () => {
    setFeedback(null)
    const s = await api()?.status()
    if (!s) throw new Error('integrations_unavailable')
    setStatus(s)
    setLoadError(false)
    statusListener.current?.(s)
  }, [])

  useEffect(() => {
    void refresh().catch(() => setLoadError(true))
  }, [refresh])

  const copy = async (text: string, key: string) => {
    if (copyLock.current) return
    copyLock.current = true
    setCopying(key)
    setCopied(null)
    setCopyError(false)
    try {
      if (!api()?.copyText) throw new Error('clipboard_unavailable')
      await api().copyText(text)
      setCopied(key)
    } catch {
      setCopyError(true)
    } finally {
      copyLock.current = false
      setCopying(null)
    }
  }

  const checkIntegrations = async () => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    setPathVerified(false)
    setBatch(null)
    setPending(null)
    try {
      await refresh()
      if (mode !== 'skill') {
        if (status?.profiles?.some((row) => row.id === 'orca' && row.detected)) void queryOrcaMcp()
        const result = await api().checkMcp()
        const ok = result.state === 'ready'
        setFeedback({
          error: !ok,
          text: ok
            ? say(
                `本地 MCP 服务已响应，发现 ${result.tools} 个工具。`,
                `Local MCP responded with ${result.tools} tools.`,
              )
            : result.state === 'timeout'
              ? say('本地 MCP 响应超时，请稍后重试。', 'Local MCP timed out. Try again later.')
              : say(
                  '本地 MCP 服务验证失败，请检查大狗 Office 安装。',
                  'Check the local BigDogOffice installation. The MCP service did not pass verification.',
                ),
        })
      }
    } catch {
      setFeedback({ error: true, text: copyText.loadFailed })
    } finally {
      setBusy(false)
      lock.current = false
    }
  }
  const removeMcp = async (id: Exclude<FeaturedAgentId, 'orca'>) => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    try {
      const result = await api().removeAgentMcp(id)
      await refresh()
      const removed = result.action === 'removed'
      setFeedback({
        error: !removed,
        text: removed
          ? say(
              '已移除该助手的大狗 Office MCP 配置。',
              'Removed the BigDogOffice MCP entry for this assistant.',
            )
          : say(
              '配置已变化，原有内容已保留。',
              'The configuration changed. No existing settings were removed.',
            ),
      })
    } catch {
      setFeedback({
        error: true,
        text: say('请重新检测该助手的 MCP 配置。', 'Refresh to check this MCP configuration.'),
      })
    } finally {
      setBusy(false)
      lock.current = false
    }
  }
  const quickSetup = async (id: SetupChoice) => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    setRunning(id)
    setPending(null)
    setBatch(null)
    setNotice(null)
    setFeedback(null)
    try {
      ++orcaRequest.current
      const result = await api().setupAgent(id, mode)
      const orca = result.mcp?.targets.find((t) => t.id === 'orca')
      if (orca) setOrcaMcp(orca)
      const outcome = setupSummary(result, zh)
      if (mode !== 'mcp') setPathVerified(result.cli.pathReady)
      try {
        await refresh()
        setFeedback({ text: outcome, error: result.status !== 'ready' })
      } catch {
        setFeedback({ text: outcome + ' ' + copyText.loadFailed, error: true })
      }
    } catch {
      setFeedback({
        error: true,
        text: say(
          '接入未完成，请重新检测并核对安装位置。',
          'Setup did not complete. Refresh and check the destination.',
        ),
      })
    } finally {
      setRunning(null)
      lock.current = false
      setBusy(false)
    }
  }
  const verifyOrca = async () => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    setFeedback(null)
    try {
      const check = await api().checkOrca()
      const sources = check.sources.join(zh ? '、' : ', ')
      const text = {
        recognized:
          say(
            'Orca 已识别共享技能。可见来源包括 ',
            'Orca recognizes the shared skill. Sources include ',
          ) + sources,
        'provider-only': say(
          'Orca 只识别了专用目录，请安装共享技能后再检查。',
          'Orca sees provider-specific folders only. Install the shared skill and check again.',
        ),
        missing: say(
          'Orca 尚未发现技能。请核对本机共享目录后重新检测。',
          'Orca has not found the skill. Check the shared folder on this host.',
        ),
        'not-installed': say(
          '未找到本机 Orca 命令行。',
          'The Orca CLI was not found on this host.',
        ),
        timeout: say(
          'Orca 响应超时，请稍后重试。',
          'Orca did not respond in time. Retry when ready.',
        ),
        unavailable: say(
          '暂时无法读取 Orca 的技能列表，请检查应用是否正在运行。',
          'Cannot read the Orca catalog. Check that Orca is running.',
        ),
      }[check.state]
      setFeedback({ error: !check.shared, text })
    } catch {
      setFeedback({ error: true, text: copyText.loadFailed })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }
  const connect = async (rows: AgentRow[] | null) => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    setFeedback(null)
    try {
      if (rows) await api().installDetected(rows.map((r) => r.id))
      else await api().repairLauncher()
      setBatch(null)
      await refresh()
      setFeedback({
        error: false,
        text: rows
          ? say(
              '技能文件已核验。请在目标助手中新开对话。',
              'Skill files verified. Start a new chat in the target assistant.',
            )
          : say(
              '已修复启动器记录，无需修改 PATH。',
              'Launcher record repaired. PATH is unchanged.',
            ),
      })
    } catch (e) {
      setFeedback({ error: true, text: e instanceof Error ? e.message : String(e) })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const run = async () => {
    if (!pending || lock.current) return
    lock.current = true
    setBusy(true)
    try {
      if (pending.kind === 'install')
        await api()!.installSkill({ ...pending.target, replace: Boolean(pending.note) })
      else if ('agentId' in pending.target) await api()!.uninstallSkill(pending.target.agentId)
      setNotice(
        pending.kind === 'install' && !pending.agentId ? { text: t('intgInstalledHint') } : null,
      )
      setPending(null)
      await refresh()
    } catch (error) {
      setNotice({
        agentId: pending.agentId,
        text: error instanceof Error ? error.message : String(error),
      })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const askInstall = (row: AgentRow, note?: string) => {
    if (lock.current) return
    setNotice(null)
    setBatch(null)
    setFeedback(null)
    setPending({
      kind: 'install',
      path: row.state.path,
      note,
      target: { agentId: row.id },
      agentId: row.id,
    })
  }

  const askUninstall = (row: AgentRow) => {
    if (lock.current) return
    setNotice(null)
    setBatch(null)
    setFeedback(null)
    setPending({
      kind: 'uninstall',
      path: row.state.path,
      ...(row.id === 'agents'
        ? {
            note: say(
              '卸载共享技能会同时影响 Orca、Codex 等所有共用此目录的助手。',
              'All assistants using the shared folder, including Orca and Codex, will lose this skill.',
            ),
          }
        : {}),
      target: { agentId: row.id },
      agentId: row.id,
    })
  }

  const installElsewhere = async () => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    try {
      const dir = await api()?.pickSkillDir(t('intgPickDirTitle'))
      if (!dir) return
      setNotice(null)
      setBatch(null)
      setFeedback(null)
      const sep = dir.includes('\\') && !dir.includes('/') ? '\\' : '/'
      setPending({
        kind: 'install',
        path: `${dir}${sep}bigdogoffice${sep}SKILL.md`,
        target: { dir },
      })
    } catch {
      setNotice({ text: copyText.loadFailed })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const downloadZip = async (quick = false) => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    try {
      const path = await api()?.saveSkillZip(t('intgSaveZipTitle'))
      if (path) {
        const text = t('intgSavedTo', { path })
        if (quick) setFeedback({ text, error: false })
        else setNotice({ text })
      }
    } catch {
      if (quick) setFeedback({ text: copyText.saveFailed, error: true })
      else setNotice({ text: copyText.saveFailed })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const cleanLegacy = async () => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    try {
      const res = await api()!.sweepLegacySkillCopies()
      setNotice({
        legacy: true,
        text: t('intgLegacyCleaned', { n: res.removed.length, k: res.kept.length }),
      })
      await refresh()
    } catch (err) {
      setNotice({ legacy: true, text: t('intgLegacyFailed', { msg: String(err) }) })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const confirmBlock = (p: Pending) => (
    <div className="set-intg-confirm" role="group">
      <div className="set-field-desc">
        {p.kind === 'install'
          ? t('intgConfirmWrite', { path: p.path })
          : t('intgConfirmRemove', { path: p.path })}
        {p.note ? ` ${p.note}` : ''}
      </div>
      <div className="set-intg-actions">
        <button className="set-btn" disabled={busy} onClick={() => setPending(null)}>
          {t('cancel')}
        </button>
        <button
          className="set-btn primary"
          disabled={busy}
          aria-busy={busy}
          onClick={() => void run()}
        >
          {busy ? copyText.working : t('intgConfirm')}
        </button>
      </div>
    </div>
  )

  if (!status) {
    return (
      <>
        <h3 className="set-pane-title">{t('setSecIntegrations')}</h3>
        <div className="set-field-desc" role={loadError ? 'alert' : 'status'}>
          {loadError ? copyText.loadFailed : t('intgLoading')}
        </div>
        {loadError && (
          <button
            className="set-btn"
            onClick={() => {
              setLoadError(false)
              void refresh().catch(() => setLoadError(true))
            }}
          >
            {copyText.retry}
          </button>
        )}
      </>
    )
  }

  /** the per-tool copies the shared `.agents` row replaced: still read, never updated */
  const legacy = status.legacy ?? []
  const launch = status.mcpLaunch ?? mcpLaunch(status.cli)
  const bundled = status.skillVersion
  const cliTooOld =
    status.skillNeedsCli &&
    status.cli.version &&
    compare(status.cli.version, status.skillNeedsCli) < 0
  const readyRows = status.agents.filter(
    (a) => a.state.status === 'installed' || a.state.matchesBundle,
  )
  const anyInstalled = readyRows.length > 0
  const eligible = status.agents.filter(
    (a) => a.state.status === 'missing' || a.state.status === 'outdated',
  )
  const link = status.cli.discovery
  const linked = link?.state === 'current' || link?.onPath
  const repairable =
    link?.available && !link.ephemeral && (link.state === 'missing' || link.state === 'stale')
  const shared = status.agents.find((a) => a.id === 'agents')
  const command = link?.launcher ?? ''
  const quoted = command.includes('\\')
    ? `& '${command.replaceAll("'", "''")}'`
    : "'" + command.replaceAll("'", "'\\''") + "'"
  const diagnose = quoted + ' skill doctor --json'
  const showOrca = shared?.detectedReaders?.includes('Orca')

  return (
    <>
      <h3 className="set-pane-title">{t('setSecIntegrations')}</h3>

      {status.profiles && (
        <AgentQuickSetup
          status={status}
          zh={zh}
          busy={busy}
          running={running}
          disabled={!!cliTooOld}
          feedback={feedback}
          pathVerified={pathVerified}
          mode={mode}
          orcaMcp={orcaMcp}
          changeMode={(next) => {
            setMode(next)
            setFeedback(null)
            setCopied(null)
            setCopyError(false)
            if (next !== 'skill' && status.profiles?.some((r) => r.id === 'orca' && r.detected))
              void queryOrcaMcp()
          }}
          removeMcp={(id) => void removeMcp(id)}
          copyConfig={(row) => void copy(row.snippet, 'agent-' + row.id)}
          copied={copied}
          copyError={copyError}
          setup={(id) => void quickSetup(id)}
          inspectOrca={() => void verifyOrca()}
          exportSkill={() => void downloadZip(true)}
          refresh={() => void checkIntegrations()}
          manage={(row) => {
            setManagementOpen(true)
            window.requestAnimationFrame(() => {
              const target = management.current?.querySelector<HTMLElement>(
                `[data-agent="${row.targetId}"]`,
              )
              target?.scrollIntoView?.({ block: 'nearest' })
              target?.querySelector('button')?.focus()
            })
          }}
        />
      )}
      {status.profiles && (
        <button
          type="button"
          className="aq-manage"
          aria-controls="assistant-directory-options"
          aria-expanded={managementOpen}
          onClick={() => setManagementOpen((value) => !value)}
        >
          <span aria-hidden="true">{managementOpen ? '▾' : '▸'}</span>
          {say('更多助手与技能管理', 'Other assistants and skill management')}
        </button>
      )}
      {(!status.profiles || managementOpen) && (
        <section id="assistant-directory-options" className="set-intg-files" ref={management}>
          <section className="set-intg-hero">
            <div className="set-intg-hero-title">
              {status.profiles
                ? say('仅管理 Skill 文件', 'Manage skill files only')
                : t('intgHeroTitle')}
            </div>
            <div className="set-field-desc">{copyText.integrationSummary}</div>
            {link && (
              <div className="set-intg-health">
                <div className="set-intg-health-top">
                  <div className="set-field-stack">
                    <strong className="set-intg-connection" data-ready={!!linked && link.available}>
                      {!link.available
                        ? say('本机 CLI 文件不完整', 'CLI files missing')
                        : link.ephemeral
                          ? say('临时安装位置', 'Temporary installation')
                          : link.state === 'unsafe'
                            ? say('请核对启动器记录', 'Check launcher record')
                            : link.state === 'other'
                              ? say('已保留其他安装位置', 'Another installation is configured')
                              : linked
                                ? say('本机 CLI 可用', 'Local CLI available')
                                : say('需要连接 CLI', 'CLI discovery required')}
                    </strong>
                    <span className="set-field-desc">
                      {say('已匹配的技能目录', 'Matching skill folders')} {readyRows.length} /{' '}
                      {status.agents.length}
                    </span>
                  </div>
                  <div className="set-intg-actions">
                    {repairable && (
                      <button
                        className="set-btn"
                        type="button"
                        disabled={busy}
                        onClick={() => void connect(null)}
                      >
                        {say('修复入口', 'Repair launcher')}
                      </button>
                    )}
                    {!!eligible.length && !batch && (
                      <button
                        type="button"
                        className="set-btn primary"
                        disabled={busy || !link.available || link.ephemeral}
                        onClick={() => {
                          setBatch(eligible)
                          setPending(null)
                          setFeedback(null)
                        }}
                      >
                        {status.profiles
                          ? say('批量安装 Skill', 'Install skills only')
                          : say('接入已检测的助手', 'Connect detected assistants')}
                      </button>
                    )}
                    <button
                      className="set-btn"
                      type="button"
                      disabled={busy}
                      onClick={() => {
                        setBatch(null)
                        setPending(null)
                        setFeedback(null)
                        void refresh().catch(() =>
                          setFeedback({ error: true, text: copyText.loadFailed }),
                        )
                      }}
                    >
                      {say('重新检测', 'Refresh')}
                    </button>
                  </div>
                </div>
                {batch && (
                  <div className="set-intg-confirm" role="group" data-confirm-batch="">
                    <strong>
                      {say(
                        '安装或更新以下目录中的大狗 Office 技能',
                        'Install or update BigDogOffice in these folders',
                      )}
                    </strong>
                    <ul>
                      {batch.map((row) => (
                        <li key={row.id}>
                          <b>{row.id === 'agents' ? copyText.sharedAgents : row.label}</b>
                          <code>{row.state.path}</code>
                        </li>
                      ))}
                    </ul>
                    <div className="set-field-desc">
                      {say(
                        '跳过手动修改和外部副本，不修改 PATH 或 MCP 配置。',
                        'Custom and external copies are skipped. PATH and MCP are unchanged.',
                      )}
                      {legacy.some((c) => c.ours) &&
                        batch.some((r) => r.id === 'agents') &&
                        say(
                          '共享技能安装成功后，将移除由大狗安装且未改动的旧版副本。',
                          ' After installing the shared skill, BigDogOffice will remove its unchanged legacy copies.',
                        )}
                    </div>
                    <div className="set-intg-actions">
                      <button
                        type="button"
                        className="set-btn"
                        disabled={busy}
                        onClick={() => setBatch(null)}
                      >
                        {t('cancel')}
                      </button>
                      <button
                        type="button"
                        className="set-btn primary"
                        disabled={busy}
                        onClick={() => void connect(batch)}
                      >
                        {busy ? copyText.working : t('intgConfirm')}
                      </button>
                    </div>
                  </div>
                )}
                {showOrca && !status.profiles && (
                  <div className="set-intg-orca">
                    <div>
                      <b>Orca</b> ·{' '}
                      {say(
                        '在当前主机安装共享技能后，新开对话并选择 bigdogoffice。Claude Code 和 Antigravity 使用下方独立目录。',
                        'Install the shared skill on this host and select bigdogoffice in a new chat. Claude Code and Antigravity use separate folders below.',
                      )}
                    </div>
                    <button
                      type="button"
                      disabled={busy}
                      className="set-btn"
                      onClick={() => void verifyOrca()}
                    >
                      {say('检查 Orca', 'Check Orca')}
                    </button>
                  </div>
                )}
                {feedback && (
                  <p
                    role={feedback.error ? 'alert' : 'status'}
                    className={feedback.error ? 'set-runtime-error' : 'set-field-desc'}
                  >
                    {feedback.text}
                  </p>
                )}
              </div>
            )}
          </section>
          {copyError && (
            <p className="set-runtime-error" role="alert">
              {copyText.copyFailed}
            </p>
          )}
          <span className="set-sr-only" role="status">
            {copying ? copyText.working : copied ? copyText.copied : ''}
          </span>

          <h4 className="set-pane-subtitle set-intg-step">
            {!status.profiles && <span className="set-intg-step-no">1</span>}
            {t('intgStep1Title')}
            <span className="set-intg-version">{t('intgSkillVersion', { v: bundled })}</span>
          </h4>
          <div className="set-field-desc set-intg-lead">
            {t('intgStep1Desc')} {t('intgStep1Update')}
          </div>
          {cliTooOld && (
            <div className="set-field-desc set-intg-warn">
              {t('intgCliNeedsUpdate', { v: status.skillNeedsCli })}
            </div>
          )}

          {status.agents.map((row) => {
            const { state } = row
            return (
              <div
                key={row.id}
                className="set-intg-row"
                data-agent={row.id}
                data-state={state.status}
              >
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label" title={row.label}>
                        {row.id === 'agents' ? copyText.sharedAgents : row.label}
                      </div>
                      {row.id === 'agents' && (
                        <div className="set-field-desc">
                          {row.detectedReaders?.length
                            ? say('检测到相关配置的助手包括 ', 'Detected configurations for ') +
                              row.detectedReaders.join(zh ? '、' : ', ') +
                              ' · '
                            : ''}
                          {copyText.sharedAgentsHint}
                        </div>
                      )}
                      <div className="set-field-desc set-intg-state" data-tip={state.path}>
                        {stateText(t, state, bundled)}
                      </div>
                    </div>
                  </div>
                  <div className="set-intg-actions">
                    {state.status === 'missing' && (
                      <button className="set-btn primary" onClick={() => askInstall(row)}>
                        {t('intgInstall')}
                      </button>
                    )}
                    {(state.status === 'outdated' ||
                      (state.status === 'foreign' &&
                        (state.older || (!state.matchesBundle && link)))) && (
                      <button
                        className="set-btn primary"
                        onClick={() =>
                          askInstall(
                            row,
                            state.status === 'foreign'
                              ? say(
                                  '当前副本由其他方式安装，确认后会被替换。',
                                  'This will replace a manually installed copy.',
                                )
                              : undefined,
                          )
                        }
                      >
                        {t('intgUpdate')}
                      </button>
                    )}
                    {state.status === 'modified' && (
                      <button
                        className="set-btn primary"
                        onClick={() => askInstall(row, t('intgConfirmOverwriteModified'))}
                      >
                        {t('intgUpdate')}
                      </button>
                    )}
                    {state.status === 'newer' && (
                      <button
                        className="set-btn"
                        onClick={() =>
                          askInstall(
                            row,
                            say(
                              '此操作会用内置版本替换较新版本。',
                              'This replaces the newer version with the bundled one.',
                            ),
                          )
                        }
                      >
                        {t('intgReinstall', { v: bundled })}
                      </button>
                    )}
                    {state.status === 'occupied' && (
                      <span className="set-field-desc">
                        {say('保留现有目录', 'Existing folder preserved')}
                      </span>
                    )}
                    {(state.status === 'installed' || state.status === 'outdated') && (
                      <button className="set-btn" onClick={() => askUninstall(row)}>
                        {t('intgUninstall')}
                      </button>
                    )}
                  </div>
                </div>
                {pending?.agentId === row.id && confirmBlock(pending)}
                {notice?.agentId === row.id && (
                  <div className="set-field-desc set-intg-notice">{notice.text}</div>
                )}
              </div>
            )
          })}

          {legacy.length > 0 && (
            <div className="set-intg-row" data-agent="legacy">
              <div className="set-field">
                <div className="set-field-text">
                  <div className="set-field-stack">
                    <div className="set-field-label">{t('intgLegacyTitle')}</div>
                    <div className="set-field-desc">
                      {t('intgLegacyDesc', { n: legacy.length })}
                    </div>
                    <ul className="set-intg-legacy">
                      {legacy.map((c) => (
                        <li key={c.path} className="set-intg-legacy-item">
                          {c.label} — {c.path}
                        </li>
                      ))}
                    </ul>
                  </div>
                </div>
                <div className="set-intg-actions">
                  <button className="set-btn" disabled={busy} onClick={() => void cleanLegacy()}>
                    {t('intgLegacyClean')}
                  </button>
                </div>
              </div>
              {notice?.legacy && (
                <div className="set-field-desc set-intg-notice">{notice.text}</div>
              )}
            </div>
          )}

          <details className="set-intg-details" open={status.agents.length === 0}>
            <summary>{t('intgOtherToggle')}</summary>
            <div className="set-field-desc set-intg-lead">{t('intgOtherDesc')}</div>

            <div className="set-intg-option">
              <span className="set-intg-option-letter">A</span>
              <div className="set-field-stack">
                <div className="set-field-label">{t('intgOtherFolderTitle')}</div>
                <div className="set-field-desc">{t('intgOtherFolderDesc')}</div>
              </div>
              <button className="set-btn" disabled={busy} onClick={() => void installElsewhere()}>
                {t('intgInstallElsewhere')}
              </button>
            </div>

            <div className="set-intg-option">
              <span className="set-intg-option-letter">B</span>
              <div className="set-field-stack">
                <div className="set-field-label">{t('intgOtherZipTitle')}</div>
                <div className="set-field-desc">{t('intgOtherZipDesc')}</div>
              </div>
              <button className="set-btn" disabled={busy} onClick={() => void downloadZip()}>
                {t('intgDownloadZip')}
              </button>
            </div>

            {pending && !pending.agentId && confirmBlock(pending)}
            {notice && !notice.agentId && (
              <div className="set-field-desc set-intg-notice">{notice.text}</div>
            )}
          </details>
        </section>
      )}
      <h4 className="set-pane-subtitle set-intg-step">
        {!status.profiles && <span className="set-intg-step-no">2</span>}
        {t('intgStep2Title')}
      </h4>
      <div className="set-field-desc set-intg-lead">
        {status.profiles
          ? say(
              '在助手中新建对话并选择 bigdogoffice，或直接试试下面的请求。',
              'In a new chat, select bigdogoffice or try one of these requests.',
            )
          : anyInstalled
            ? t('intgStep2Desc')
            : t('intgStep2DescBefore')}
      </div>
      <div className="set-intg-examples">
        {EXAMPLE_KEYS.map((key) => (
          <div key={key} className="set-intg-example">
            <span className="set-intg-example-text">“{t(key)}”</span>
            <button
              className="set-btn"
              disabled={!!copying}
              aria-busy={copying === key}
              onClick={() => copy(t(key), key)}
            >
              {copied === key ? t('intgCopied') : t('intgCopy')}
            </button>
          </div>
        ))}
      </div>

      <details className="set-intg-details set-intg-cli">
        <summary>{t('intgCliTitle')}</summary>
        {!status.cli.ephemeral && status.cli.status !== 'present' && (
          <button
            className="set-btn"
            disabled={busy}
            onClick={async () => {
              if (lock.current) return
              lock.current = true
              setBusy(true)
              try {
                await api().installCli()
                await refresh()
              } catch (error) {
                setNotice({ text: error instanceof Error ? error.message : String(error) })
              } finally {
                lock.current = false
                setBusy(false)
              }
            }}
          >
            {t('intgCliEnable')}
          </button>
        )}
        <div className="set-field-desc set-intg-lead">
          {status.cli.ephemeral
            ? t('intgCliEphemeral')
            : status.cli.status === 'present'
              ? t('intgCliReady', { v: status.cli.version, path: status.cli.location ?? '' })
              : link
                ? say(
                    '终端 PATH 尚未配置。有有效启动器记录时，助手可按完整路径运行命令。',
                    'The CLI is not on PATH. With a valid launcher record the assistant can use its absolute path.',
                  )
                : t('intgCliNotOnPath', { v: status.cli.version })}
        </div>
        {link?.available && (
          <div className="set-intg-code">
            <code>{diagnose}</code>
            <button
              className="set-btn"
              type="button"
              disabled={!!copying}
              onClick={() => void copy(diagnose, 'doctor')}
            >
              {copied === 'doctor' ? copyText.copied : say('复制诊断命令', 'Copy diagnosis')}
            </button>
          </div>
        )}
        {status.cli.status !== 'present' && status.cli.manual && !status.cli.ephemeral && (
          <div className="set-intg-code">
            <code>{status.cli.manual}</code>
            <button
              className="set-btn"
              disabled={!!copying}
              aria-busy={copying === 'manual'}
              onClick={() => copy(status.cli.manual!, 'manual')}
            >
              {copied === 'manual' ? t('intgCopied') : t('intgCopy')}
            </button>
          </div>
        )}
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <div className="set-field-desc">{t('intgCliLauncher')}</div>
              <div className="set-field-value set-intg-path" data-tip={status.cli.launcherDir}>
                {status.cli.launcherDir}
              </div>
            </div>
          </div>
          <div className="set-intg-actions">
            <button
              className="set-btn"
              disabled={!!copying}
              aria-busy={copying === 'path'}
              onClick={() => copy(status.cli.launcherDir, 'path')}
            >
              {copied === 'path' ? t('intgCopied') : t('intgCopyPath')}
            </button>
          </div>
        </div>
      </details>
      <details className="set-intg-details set-intg-mcp">
        <summary>{copyText.advancedMcp}</summary>
        <h5 className="set-intg-sub">
          <span className="set-intg-option-letter">A</span>
          {t('intgMcpStdioTitle')}
        </h5>
        <div className="set-field-desc set-intg-lead">{t('intgMcpStdioDesc')}</div>
        {status.cli.ephemeral ? (
          <div className="set-field-desc set-intg-lead">{t('intgCliEphemeral')}</div>
        ) : (
          <>
            <div className="set-intg-option">
              <div className="set-field-stack">
                <div className="set-field-label">{t('intgMcpClaudeTitle')}</div>
                <div className="set-field-desc">{t('intgMcpClaudeDesc')}</div>
                <div className="set-intg-code">
                  <code>{mcpClaudeCommand(launch)}</code>
                  <button
                    className="set-btn"
                    disabled={!!copying}
                    aria-busy={copying === 'mcp-claude'}
                    onClick={() => copy(mcpClaudeCommand(launch), 'mcp-claude')}
                  >
                    {copied === 'mcp-claude' ? t('intgCopied') : t('intgCopy')}
                  </button>
                </div>
              </div>
            </div>
            <div className="set-intg-option">
              <div className="set-field-stack">
                <div className="set-field-label">{t('intgMcpOtherTitle')}</div>
                <div className="set-field-desc">{t('intgMcpOtherDesc')}</div>
                <div className="set-intg-code set-intg-code-block">
                  <code>{mcpConfigJson(launch)}</code>
                  <button
                    className="set-btn"
                    disabled={!!copying}
                    aria-busy={copying === 'mcp-json'}
                    onClick={() => copy(mcpConfigJson(launch), 'mcp-json')}
                  >
                    {copied === 'mcp-json' ? t('intgCopied') : t('intgCopy')}
                  </button>
                </div>
              </div>
            </div>
          </>
        )}
        <div className="set-field-desc set-intg-lead">{t('intgMcpNote')}</div>
      </details>

      <details
        className="set-intg-details set-intg-mcp-http"
        onToggle={(event) => setMcpOpen(event.currentTarget.open)}
      >
        <summary>{t('intgMcpPartTitle')}</summary>
        <div className="set-field-desc set-intg-lead">{t('intgMcpPartDesc')}</div>
        {mcpOpen && <McpServerSection t={t} />}
      </details>
      <ModelUsagePanel source="mcp" lang={lang} />
    </>
  )
}

function stateText(t: TFunc, state: SkillInstallState, bundled: string): string {
  const v = state.installedVersion ?? ''
  switch (state.status) {
    case 'missing':
      return t('intgStateMissing')
    case 'installed':
      return t('intgStateInstalled', { v })
    case 'outdated':
      return t('intgStateOutdated', { v, next: bundled })
    case 'modified':
      return t('intgStateModified', { v })
    case 'foreign':
      return t('intgStateForeign', { v })
    case 'newer':
      return t('intgStateNewer', { v })
    case 'occupied':
      return t('intgStateOccupied')
  }
}

function compare(a: string, b: string): number {
  const pa = a.split('.').map(Number)
  const pb = b.split('.').map(Number)
  for (let i = 0; i < 3; i++) {
    const d = (pa[i] ?? 0) - (pb[i] ?? 0)
    if (d) return d
  }
  return 0
}

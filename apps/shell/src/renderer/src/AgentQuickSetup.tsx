import { useState } from 'react'
import {
  ArrowDownload20Regular,
  ArrowSync20Regular,
  CheckmarkCircle20Regular,
  ChevronDown16Regular,
  Code20Regular,
  Layer20Regular,
  PeopleTeam20Regular,
  Sparkle20Regular,
  WindowConsole20Regular,
} from '@fluentui/react-icons'
import type {
  FeaturedAgentId,
  IntegrationsStatus,
  SetupProfile,
  SetupReport,
  SetupMode,
  McpTarget,
} from '../../shared/integrations-api'
import './agent-quick-setup.css'

const icons = {
  'claude-code': Sparkle20Regular,
  codex: WindowConsole20Regular,
  orca: Layer20Regular,
  opencode: Code20Regular,
  workbuddy: PeopleTeam20Regular,
}

export type SetupChoice = FeaturedAgentId | 'all'
const namesById: Record<FeaturedAgentId, string> = {
  'claude-code': 'Claude Code',
  codex: 'Codex',
  orca: 'Orca',
  opencode: 'OpenCode',
  workbuddy: 'WorkBuddy',
}

function matches(row: SetupProfile) {
  return row.state.status === 'installed' || !!row.state.matchesBundle
}
function protectedCopy(row: SetupProfile) {
  return !matches(row) && !['missing', 'outdated'].includes(row.state.status)
}

export function setupSummary(result: SetupReport, zh: boolean) {
  const say = (cn: string, en: string) => (zh ? cn : en)
  const names = result.targets
    .filter((t) => t.action === 'protected')
    .flatMap((t) => t.readers)
    .map((id) => namesById[id as FeaturedAgentId] ?? id)
    .join(zh ? '、' : ', ')
  const notes: Record<SetupReport['issues'][number], string> = {
    mcp_check: say(
      'MCP 启动或工具检查失败，未写入 MCP 配置。',
      'MCP startup or tool verification failed. No MCP settings were written.',
    ),
    mcp_incomplete:
      (result.mcp?.targets
        .filter((t) => t.status !== 'registered')
        .map((t) => namesById[t.id])
        .join(zh ? '、' : ', ') ?? '') +
      say(' 的 MCP 需要处理，展开对应行可查看。', ' · Expand these rows to review MCP settings.'),
    no_targets: say(
      '未检测到可批量安装的助手。可直接选择下方任一助手。',
      'No assistant detected. Choose one below to prepare its skill.',
    ),
    protected:
      say(
        '已保留以下助手的自定义或较新文件，请在技能管理中核对。',
        'Kept existing copies. Check these assistants under Manage skills. ',
      ) + names,
    missing_cli: say(
      '内置 CLI 不完整，请修复大狗 Office 安装。',
      'Bundled CLI files are missing. Repair the BigDogOffice installation.',
    ),
    temporary_cli: say(
      '请先将大狗 Office 安装到固定位置。',
      'Install BigDogOffice in a permanent location first.',
    ),
    invalid_cli: say(
      '内置 CLI 启动检查失败，技能未改动。',
      'The bundled CLI did not start. Skills were left unchanged.',
    ),
    old_cli: say(
      '内置 CLI 版本过低，请更新大狗 Office。',
      'Update BigDogOffice to get a compatible CLI.',
    ),
    skill_write: say(
      '技能写入或回读失败，请核对目标目录和写入权限。',
      'Skill verification failed. Check the destination and write permissions.',
    ),
    custom_launcher: say(
      '现有启动器指向其他位置或需要核对，已保留原设置。',
      'The existing launcher was preserved. Check the configured path.',
    ),
    launcher_write: say(
      '未能保存启动器记录，请检查用户目录权限。',
      'Could not save the launcher record. Check user folder permissions.',
    ),
    path_shadowed: say(
      '已保留 PATH 中已有的同名命令。可使用大狗 Office 的完整启动路径。',
      'An existing command takes precedence on PATH. Use the absolute BigDogOffice launcher.',
    ),
    path_unavailable: say('未能配置用户 PATH。', 'Could not set the user PATH.'),
    path_pending: say(
      '命令行链接已创建，终端还需加载用户命令目录。',
      'The link was created. Add the user bin folder to your terminal PATH.',
    ),
    orca_unconfirmed: say(
      'Orca 暂未确认共享技能，请打开 Orca 后再次检查。',
      'Open Orca and check again to confirm skill discovery.',
    ),
  }
  const messages: string[] = []
  if (result.targets.some((row) => row.verified) && result.cli.verified) {
    if (result.cli.pathReady && result.cli.launcher.state === 'current')
      messages.push(say('Skill 和 CLI 已就绪。', 'Skill and CLI are ready.'))
    else messages.push(say('技能文件已核验。', 'Skill files verified.'))
  }
  if (result.orca?.shared)
    messages.push(say('Orca 已识别共享技能。', 'Orca recognizes the shared skill.'))
  if (result.mcp?.probe?.state === 'ready') {
    const n = result.mcp.targets.filter((t) => t.status === 'registered').length
    messages.push(
      say(
        `MCP 检查通过，发现 ${result.mcp.probe.tools} 个工具。`,
        `MCP verified · ${result.mcp.probe.tools} tools. `,
      ),
    )
    if (n) messages.push(say(`已为 ${n} 个助手注册。`, `Registered for ${n} assistant(s). `))
  }
  for (const code of result.issues) messages.push(notes[code])
  if (
    result.mode !== 'mcp' &&
    !result.cli.pathReady &&
    result.cli.launcher.state === 'current' &&
    result.cli.verified
  )
    messages.push(say('助手仍可通过启动器调用。', 'The assistant can still use the launcher.'))
  if (result.status === 'ready')
    messages.push(
      result.mode === 'mcp'
        ? say('重启助手或新建对话后使用。', 'Restart the assistant or open a new chat.')
        : say(
            '重新打开终端或新建对话，选择 bigdogoffice。',
            'Open a new terminal or chat and select bigdogoffice.',
          ),
    )
  return messages.join(zh ? '' : ' ')
}

interface Props {
  status: IntegrationsStatus
  mode: SetupMode
  orcaMcp?: McpTarget
  changeMode: (mode: SetupMode) => void
  removeMcp: (id: Exclude<FeaturedAgentId, 'orca'>) => void
  copyConfig: (row: McpTarget) => void
  copied: string | null
  copyError: boolean
  zh: boolean
  busy: boolean
  running: SetupChoice | null
  disabled: boolean
  feedback: { text: string; error: boolean } | null
  pathVerified: boolean
  setup: (id: SetupChoice) => void
  refresh: () => void
  exportSkill: () => void
  inspectOrca: () => void
  manage: (row: SetupProfile) => void
}
export function AgentQuickSetup({
  status,
  zh,
  busy,
  running,
  disabled,
  feedback,
  pathVerified,
  setup,
  refresh,
  exportSkill,
  inspectOrca,
  manage,
  mode,
  changeMode,
  removeMcp,
  copyConfig,
  orcaMcp,
  copied,
  copyError,
}: Props) {
  const [expanded, setExpanded] = useState<FeaturedAgentId>()
  const [confirm, setConfirm] = useState<FeaturedAgentId>()
  const skill = mode !== 'mcp'
  const mcp = mode !== 'skill'
  const say = (cn: string, en: string) => (zh ? cn : en)
  const rows = (status.profiles ?? []).map((row) =>
    row.id === 'orca' && orcaMcp ? { ...row, mcp: orcaMcp } : row,
  )
  const labels: Record<McpTarget['status'], string> = {
    registered: say('MCP 已注册', 'MCP registered'),
    absent: say('待注册 MCP', 'MCP not registered'),
    unchecked: say('连接时检查 Orca', 'Check Orca on setup'),
    manual: say('请手动配置 MCP', 'Manual setup required'),
    occupied: say('已保留同名服务', 'Existing server kept'),
    stale: say('已保留自定义配置', 'Existing configuration kept'),
    approval: say('待授权 MCP', 'Approval required'),
    disabled: say('请在 Orca 中启用', 'Enable in Orca'),
    failed: say('MCP 待复核', 'Check MCP registration'),
    unavailable: say('未连接本机 Orca', 'Local Orca unavailable'),
  }
  const modes: Record<SetupMode, string> = {
    skill: 'Skill + CLI',
    mcp: 'MCP',
    both: say('全部', 'Both'),
  }
  const info: Record<SetupMode, string> = {
    skill: say(
      '安装大狗 Office Skill 并配置本机 CLI 和用户 PATH。不会下载助手或更改模型。',
      'Install the BigDogOffice skill and set up the local CLI and user PATH. Assistant apps and models stay unchanged.',
    ),
    mcp: say(
      '注册本地 stdio 服务，助手可直接调用文档读写工具。无需修改 PATH 或开放网络端口。',
      'Register a local stdio server for document tools. No PATH changes or network ports.',
    ),
    both: say(
      '安装 Skill，配置 CLI 和用户 PATH，并为每个助手注册本地 MCP 文档读写工具。',
      'Install the skill, set up the CLI and user PATH, and register local MCP document tools for each assistant.',
    ),
  }
  const { cli } = status
  const discovery = cli.discovery
  const usable =
    !!discovery?.available && !cli.ephemeral && !discovery.ephemeral && (!skill || !disabled)
  const pathReady =
    !!discovery?.onPath || (cli.status === 'present' && !cli.pathHint) || pathVerified
  const ready = usable && discovery?.state === 'current' && pathReady && !discovery?.shadowed
  const needsSkill = (row: SetupProfile) =>
    skill && !protectedCopy(row) && (!matches(row) || !ready)
  const needsMcp = (row: SetupProfile) =>
    mcp &&
    !!row.mcp &&
    ['absent', 'unchecked', 'approval', 'failed', 'unavailable'].includes(row.mcp.status)
  const need = rows.filter((row) => row.detected && (needsSkill(row) || needsMcp(row)))
  const label = !discovery?.available
    ? say('CLI 文件缺失', 'CLI missing')
    : cli.ephemeral || discovery.ephemeral
      ? say('临时安装', 'Temporary install')
      : disabled
        ? say('CLI 需要更新', 'CLI update required')
        : discovery.state === 'other' || discovery.state === 'unsafe' || discovery.shadowed
          ? say('保留已有入口', 'Existing launcher kept')
          : ready
            ? say('CLI 已配置', 'CLI configured')
            : discovery.state === 'current'
              ? say('待设置 PATH', 'PATH not set')
              : say('CLI 待配置', 'CLI setup needed')
  return (
    <section className="agent-quick" aria-label={say('常用助手', 'Popular assistants')}>
      <div className="aq-head">
        <div>
          <h4>{say('连接常用助手', 'Connect your assistants')}</h4>
          <div className="aq-tags">
            {skill && <span className="aq-version">Skill {status.skillVersion}</span>}
            {skill && (
              <span className="aq-health" data-ready={ready} title={discovery?.launcher}>
                {label}
              </span>
            )}
            {mcp && (
              <span className="aq-version">
                {usable ? say('本地 MCP · stdio', 'Local MCP · stdio') : label}
              </span>
            )}
          </div>
        </div>
        <div className="aq-main-actions">
          <button
            className="set-btn aq-reload"
            aria-busy={busy && !running}
            disabled={busy}
            type="button"
            aria-label={say('重新检测', 'Refresh')}
            title={
              mcp
                ? say('重新检测助手和本地 MCP 服务', 'Refresh assistants and test local MCP')
                : say('重新检测', 'Refresh')
            }
            onClick={refresh}
          >
            <ArrowSync20Regular />
          </button>
          {need.length > 0 && (
            <button
              type="button"
              className="set-btn primary"
              data-quick-all=""
              disabled={busy || !usable}
              onClick={() => setup('all')}
            >
              {running === 'all'
                ? say('配置中…', 'Connecting…')
                : say('一键安装已检测项', 'Set up detected') + ' (' + need.length + ')'}
            </button>
          )}
        </div>
      </div>
      <div className="aq-mode" role="group" aria-label={say('安装内容', 'Components')}>
        {(['skill', 'mcp', 'both'] as const).map((item) => (
          <button
            type="button"
            key={item}
            disabled={busy}
            data-mode={item}
            aria-pressed={mode === item}
            onClick={() => {
              setExpanded(undefined)
              setConfirm(undefined)
              changeMode(item)
            }}
          >
            {modes[item]}
          </button>
        ))}
      </div>
      <p className="aq-caption">{info[mode]}</p>
      <div className="aq-list">
        {rows.map((row) => {
          const Icon = icons[row.id]
          const guarded = skill && protectedCopy(row)
          const config = row.mcp
          const configured = config?.status === 'registered'
          const ok = (!skill || (matches(row) && ready)) && (!mcp || configured)
          const orca = row.id === 'orca'
          const detailsOpen = expanded === row.id
          const toggle = () => {
            setConfirm(undefined)
            setExpanded(detailsOpen ? undefined : row.id)
          }
          const review = !!mcp && !needsMcp(row) && !configured && !needsSkill(row)
          const busyHere = running === row.id || (running === 'all' && need.includes(row))
          const shared = row.targetId === 'agents'
          const skillNote = guarded
            ? say('已有文件需核对', 'Check existing files')
            : !row.detected
              ? matches(row)
                ? say('技能已预置', 'Skill staged')
                : say('未检测到配置，可预置', 'No profile yet. Preinstall available')
              : row.state.status === 'outdated'
                ? say('技能需要更新', 'Skill update available')
                : matches(row)
                  ? ready
                    ? say('技能已就绪', 'Skill ready')
                    : say('技能已安装', 'Skill installed')
                  : say('待安装技能', 'Skill not installed')
          const mcpNote =
            mode === 'mcp' && configured
              ? say('本地 stdio 服务', 'Local stdio server')
              : config
                ? config.status === 'absent' && !row.detected
                  ? say('未检测到配置，可预置', 'Preconfigure MCP')
                  : labels[config.status]
                : ''
          const note = [
            ...new Set([skill ? skillNote : '', mcp ? mcpNote : ''].filter(Boolean)),
          ].join(' · ')
          const skillReview = guarded && !needsMcp(row)
          const checkSkill = ok && orca && !mcp
          const action = busyHere
            ? say('正在配置…', 'Working…')
            : review
              ? say('查看配置', 'Review MCP')
              : skillReview
                ? say('核对文件', 'Review')
                : ok
                  ? checkSkill
                    ? say('检查 Orca', 'Check Orca')
                    : mode === 'mcp'
                      ? say('已注册', 'Registered')
                      : say('已就绪', 'Ready')
                  : mcp && (!needsSkill(row) || mode === 'mcp')
                    ? config?.status === 'unavailable'
                      ? say('重试连接', 'Reconnect')
                      : say('注册 MCP', 'Register MCP')
                    : mode === 'both'
                      ? say('一键配置', 'Set up both')
                      : matches(row)
                        ? say('配置 CLI', 'Set up CLI')
                        : row.state.status === 'outdated'
                          ? say('一键更新', 'Update')
                          : say('一键安装', 'Install')
          const title = mcp ? (config?.file ?? 'Orca · local.bigdogoffice-mcp') : row.state.path
          return (
            <div
              key={row.id}
              className="aq-row"
              data-assistant={row.id}
              data-skill={row.state.status}
              data-mcp={config?.status}
              data-ready={ok}
            >
              <span className="aq-icon" aria-hidden="true">
                <Icon />
              </span>
              <div className="aq-identity" title={title}>
                <div className="aq-name">
                  <b>{row.label}</b>
                  {skill && shared && <span>{say('共享', 'Shared')}</span>}
                </div>
                <small>{note}</small>
              </div>
              <div className="aq-end">
                {ok && !checkSkill ? (
                  <span className="aq-done">
                    <CheckmarkCircle20Regular />
                    {action}
                  </span>
                ) : (
                  <button
                    type="button"
                    className={'set-btn ' + (ok || review || skillReview ? '' : 'aq-install')}
                    disabled={busy || (!skillReview && !review && !usable)}
                    title={title}
                    aria-busy={busyHere}
                    onClick={() =>
                      review
                        ? toggle()
                        : skillReview
                          ? manage(row)
                          : checkSkill
                            ? inspectOrca()
                            : setup(row.id)
                    }
                  >
                    {action}
                  </button>
                )}
                {mcp && config && (
                  <button
                    type="button"
                    className="aq-config"
                    aria-label={row.label + say(' 的 MCP 配置', ' MCP settings')}
                    aria-expanded={detailsOpen}
                    onClick={toggle}
                    disabled={busy}
                  >
                    <ChevronDown16Regular />
                  </button>
                )}
              </div>
              {mcp && config && detailsOpen && (
                <div className="aq-config-panel">
                  <strong>{config.file ?? 'Orca · local.bigdogoffice-mcp'}</strong>
                  {orca && (
                    <p>
                      {configured
                        ? say(
                            '如需关闭，请在 Orca 的插件设置中停用 BigDogOffice MCP。',
                            'Disable BigDogOffice MCP under Plugins in Orca to disconnect.',
                          )
                        : say(
                            '请启动本机 Orca 并启用插件。首次注册需确认权限，也可复制配置到 Orca 设置中的 MCP 服务器。',
                            'Start local Orca and enable plugins. Confirm the first registration or paste the configuration under MCP servers in Orca Settings.',
                          )}
                    </p>
                  )}
                  {!orca && config.action === 'review' && (
                    <p>
                      {say(
                        '现有配置无法安全合并。请核对文件，下面仅展示大狗 Office 的配置。',
                        'This file needs a manual review. Only BigDogOffice settings are shown below.',
                      )}
                    </p>
                  )}
                  <pre>{config.snippet}</pre>
                  <div className="aq-config-actions">
                    <button
                      className="set-btn"
                      type="button"
                      disabled={busy || !usable}
                      onClick={() => copyConfig(config)}
                    >
                      {copied === 'agent-' + row.id
                        ? say('已复制', 'Copied')
                        : say('复制配置', 'Copy configuration')}
                    </button>
                    {copyError && <span role="alert">{say('复制失败', 'Copy failed')}</span>}
                    {configured &&
                      row.id !== 'orca' &&
                      (confirm === row.id ? (
                        <>
                          <span>
                            {say(
                              '仅移除此助手的大狗 Office MCP？',
                              'Remove only BigDogOffice MCP?',
                            )}
                          </span>
                          <button
                            className="set-btn"
                            type="button"
                            disabled={busy}
                            onClick={() => {
                              const id = row.id
                              if (id !== 'orca') removeMcp(id)
                              setConfirm(undefined)
                            }}
                          >
                            {say('确认移除', 'Confirm')}
                          </button>
                          <button
                            className="set-btn"
                            type="button"
                            onClick={() => setConfirm(undefined)}
                          >
                            {say('取消', 'Cancel')}
                          </button>
                        </>
                      ) : (
                        <button
                          className="set-btn"
                          type="button"
                          disabled={busy}
                          onClick={() => setConfirm(row.id)}
                        >
                          {say('移除 MCP', 'Remove MCP')}
                        </button>
                      ))}
                  </div>
                </div>
              )}
            </div>
          )
        })}
      </div>
      {feedback && (
        <div
          role={feedback.error ? 'alert' : 'status'}
          className="aq-result"
          data-error={feedback.error}
        >
          {feedback.text}
        </div>
      )}
      <div className="aq-foot">
        <span>
          {mcp
            ? say(
                'MCP 按助手独立注册。展开各行可复制配置。',
                'MCP is registered per assistant. Expand a row to copy its configuration.',
              )
            : say(
                'Codex、Orca 和 OpenCode 共用一份 Skill，安装一次即可。',
                'Codex, Orca and OpenCode use one shared skill.',
              )}
        </span>
        <button type="button" className="set-btn" disabled={busy} onClick={exportSkill}>
          <ArrowDownload20Regular />
          {say('导出 Skill ZIP', 'Export skill ZIP')}
        </button>
      </div>
    </section>
  )
}

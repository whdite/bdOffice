import { bundledCliVersionFor } from './cli-version.mjs'
import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { app, clipboard, dialog, ipcMain, type BrowserWindow } from 'electron'
import {
  bundledMcpLaunch,
  featuredProfiles,
  isFeatured,
  orcaMcpStatus,
  probeMcp,
  type McpProbe,
  removeRegisteredMcp,
  setupAgents,
  type OrcaGrant,
} from '@genoffice/cli/agent-setup'
import { inspectCliLink, installCliLink } from '@genoffice/cli/install'
import {
  agentTarget,
  bundledSkillFrom,
  buildSkillZip,
  currentSkillInstalled,
  detectAgents,
  findLegacySkillCopies,
  installSkillBatch,
  LEDGER_KEY,
  ledgerFromSettings,
  readInstallState,
  sweepLegacySkillCopies,
  uninstallSkillBatch,
  type BundledSkill,
  type SkillLedger,
} from '@genoffice/cli/agent-skills'
import { readAppSettings, writeAppSetting } from './app-settings'
import { isEphemeralInstall, launcherFilePath, writeLauncherFile } from './cli-link'
import { checkOrcaSkill } from '@genoffice/cli/orca-discovery'
import { inspectLauncherDiscovery } from '@genoffice/cli/launcher-discovery'
import {
  importSkillDir,
  importSkillMd,
  importSkillZip,
  installRecommendedSkill,
  isKnownSkillPath,
  readSkillBody,
  removeSkill,
  recommendedSkills,
  skillsRoot,
  usableSkills,
} from './imported-skills'
import { isInstallableSkillDir } from './skill-target'
import {
  INTEGRATIONS_CHANNELS,
  type AgentId,
  type IntegrationsStatus,
  type LegacySweepResult,
  type SkillInstallState,
} from '../shared/integrations-api'
import type { FoundSkill, RecommendedSkill } from '../shared/found-skill'

export interface IntegrationsDeps {
  settingsPath: () => string
  /** the shell window dialogs attach to */
  window: () => BrowserWindow | null
  /** directory holding bigdogoffice / bigdogoffice.cmd and, packaged, skills/bigdogoffice/SKILL.md */
  cliDir: string
  /** skills/bigdogoffice/SKILL.md (repo file in dev, Resources/cli/skills/... packaged) */
  skillPath: string
  /** packages/cli/package.json (its version is the CLI version) */
  cliPackageJson: string
  packagedAppVersion?: string
  /** skills/recommended (repo dir in dev, Resources/cli/skills/recommended packaged) */
  recommendedSkillsDir: string
}

/** Settings → Integrations: probe, install, uninstall, zip. No write happens without a click in that pane. */
export function registerIntegrationsIpc(deps: IntegrationsDeps): void {
  const pickedDirectories = new Set<string>()
  let settingUp = false
  const mutations = new Set<string>([
    INTEGRATIONS_CHANNELS.setupAgent,
    INTEGRATIONS_CHANNELS.removeAgentMcp,
    INTEGRATIONS_CHANNELS.installCli,
    INTEGRATIONS_CHANNELS.installSkill,
    INTEGRATIONS_CHANNELS.installDetected,
    INTEGRATIONS_CHANNELS.repairLauncher,
    INTEGRATIONS_CHANNELS.sweepLegacySkillCopies,
    INTEGRATIONS_CHANNELS.uninstallSkill,
  ])
  const handle: typeof ipcMain.handle = (channel, listener) =>
    ipcMain.handle(channel, (event, ...args) => {
      const contents = deps.window()?.webContents
      if (
        !contents ||
        contents.isDestroyed() ||
        event.sender !== contents ||
        event.senderFrame !== contents.mainFrame
      )
        throw new Error('Integrations require the trusted settings window.')
      if (settingUp && mutations.has(channel))
        throw new Error('Assistant setup is already in progress.')
      return listener(event, ...args)
    })
  const discovery = () => inspectLauncherDiscovery(deps.cliDir, process.env)
  const rememberLauncher = (explicit = false) => {
    const current = discovery()
    if (
      !current.available ||
      current.ephemeral ||
      isEphemeralInstall(process.resourcesPath, process.env)
    ) {
      if (explicit) throw new Error('The local BigDogOffice launcher is missing or temporary.')
      return false
    }
    if (current.state === 'unsafe' || current.state === 'other') {
      if (explicit) throw new Error('An existing custom launcher is being preserved.')
      return false
    }
    return writeLauncherFile(launcherFilePath(process.env), deps.cliDir)
  }
  const bundled = (): BundledSkill => bundledSkillFrom(readFileSync(deps.skillPath), deps.skillPath)
  const ledger = (): SkillLedger => ledgerFromSettings(readAppSettings(deps.settingsPath()))
  const saveLedger = (l: SkillLedger) => writeAppSetting(deps.settingsPath(), LEDGER_KEY, l)
  // the only non-agent directory installSkill may write to is the one the user just picked
  let pickedSkillDir: string | null = null
  const vouchedSkillDirs = (): string[] => [
    ...detectAgents().map((a) => a.skillsDir),
    ...(pickedSkillDir ? [pickedSkillDir] : []),
  ]
  const stateOf = (skillsDir: string): SkillInstallState =>
    readInstallState(skillsDir, bundled(), ledger())

  handle(INTEGRATIONS_CHANNELS.status, (): IntegrationsStatus => {
    const skill = bundled()
    const l = ledger()
    const launcher = join(
      deps.cliDir,
      process.platform === 'win32' ? 'bigdogoffice.cmd' : 'bigdogoffice',
    )
    return {
      cli: {
        ...inspectCliLink({ launcher }),
        launcherDir: deps.cliDir,
        discovery: discovery(),
        ephemeral: app.isPackaged && isEphemeralInstall(process.resourcesPath, process.env),
        version: cliVersion(deps.cliPackageJson, deps.packagedAppVersion),
      },
      profiles: featuredProfiles(skill, l, process.env, deps.cliDir),
      mcpLaunch: bundledMcpLaunch(deps.cliDir),
      skillVersion: skill.version,
      skillNeedsCli: /^\s+cli:\s*['"]?>=\s*(\d+\.\d+\.\d+)/m.exec(skill.text)?.[1] ?? '',
      agents: detectAgents().map((a) => ({ ...a, state: readInstallState(a.skillsDir, skill, l) })),
      legacy: findLegacySkillCopies(l),
    }
  })

  // Only the host can authorize the exact grant from the local Orca CLI.
  // Renderer callers can neither pass a fingerprint nor choose a command.
  const confirmOrca = async (grant: OrcaGrant) => {
    const owner = deps.window()
    if (!owner || owner.isDestroyed()) return false
    const zh = (process.env.GENOFFICE_LANG || app.getLocale()).startsWith('zh')
    const { response } = await dialog.showMessageBox(owner, {
      type: 'question',
      title: zh ? '连接 Orca' : 'Connect Orca',
      message: zh
        ? '允许 Orca 启动大狗 Office 的本地 MCP 服务？'
        : 'Allow Orca to launch the BigDogOffice MCP server?',
      detail: [
        zh
          ? '仅添加本机 stdio 服务。Orca 中启用此服务的助手可调用本地文档读写工具。插件不包含其他代码或权限。'
          : 'Add one local stdio server. Assistants with this service enabled in Orca can read and edit local documents. The plugin has no worker or additional capabilities.',
        grant.plugin + ' ' + grant.version,
        JSON.stringify(grant.launch, null, 2),
        grant.fingerprint,
      ].join('\n'),
      buttons: zh ? ['允许并注册', '暂不注册'] : ['Allow and register', 'Not now'],
      cancelId: 1,
      defaultId: 1,
      noLink: true,
    })
    return response === 0
  }
  let checkingMcp: Promise<McpProbe> | undefined
  handle(INTEGRATIONS_CHANNELS.checkMcp, () => {
    if (!discovery().available) return { state: 'start_failed', tools: 0 }
    checkingMcp ??= probeMcp(bundledMcpLaunch(deps.cliDir), process.env).finally(() => {
      checkingMcp = undefined
    })
    return checkingMcp
  })
  handle(INTEGRATIONS_CHANNELS.checkOrcaMcp, () => orcaMcpStatus(deps.cliDir))
  handle(INTEGRATIONS_CHANNELS.removeAgentMcp, (_event, id: unknown) => {
    if (!isFeatured(id) || id === 'orca') throw new Error('Invalid MCP target.')
    return removeRegisteredMcp(id, deps.cliDir)
  })
  handle(INTEGRATIONS_CHANNELS.setupAgent, async (_event, id: unknown, mode: unknown = 'skill') => {
    if (id !== 'all' && !isFeatured(id)) throw new Error('Invalid assistant target.')
    if (mode !== 'skill' && mode !== 'mcp' && mode !== 'both')
      throw new Error('Invalid setup mode.')
    if (app.isPackaged && isEphemeralInstall(process.resourcesPath, process.env))
      throw new Error('Temporary installation.')
    settingUp = true
    try {
      const skill = bundled()
      const current = ledger()
      const selected =
        id === 'all'
          ? featuredProfiles(skill, current)
              .filter((p) => p.detected)
              .map((p) => p.id)
          : [id as string]
      return await setupAgents(selected, {
        cliDir: deps.cliDir,
        env: process.env,
        skill,
        ledger: current,
        saveLedger,
        channel: 'app',
        mode,
        confirmOrca,
      })
    } finally {
      settingUp = false
    }
  })
  handle(INTEGRATIONS_CHANNELS.checkOrca, () => checkOrcaSkill())
  handle(INTEGRATIONS_CHANNELS.repairLauncher, () => {
    rememberLauncher(true)
    const current = discovery()
    if (current.state !== 'current') throw new Error('Could not verify the CLI discovery file.')
    return current
  })

  const install = (dirs: string[], replace = false) => {
    const skill = bundled()
    const l = ledger()
    installSkillBatch(dirs, skill, l, 'app', saveLedger, replace)
    const shared = agentTarget('agents')
    if (shared && dirs.includes(shared.skillsDir) && currentSkillInstalled(l)) {
      const sweep = sweepLegacySkillCopies(l)
      if (sweep.removed.length) saveLedger(l)
    }
    rememberLauncher()
    return dirs.map(stateOf)
  }
  // The renderer can request only the ids shown by detection. Re-resolve
  // directories and recheck conflicts on the host at the time of the click.
  handle(INTEGRATIONS_CHANNELS.installDetected, (_event, ids: unknown) => {
    if (!Array.isArray(ids) || !ids.length || ids.length > 30 || new Set(ids).size !== ids.length)
      throw new Error('Invalid agent selection.')
    const rows = detectAgents()
    const dirs = ids.map((id) => {
      const target = rows.find((row) => row.id === id)
      if (!target) throw new Error('Agent list changed. Refresh before installing.')
      return target.skillsDir
    })
    return install(dirs)
  })
  handle(
    INTEGRATIONS_CHANNELS.installSkill,
    (_e, target: { agentId?: AgentId; dir?: string; replace?: boolean }): SkillInstallState => {
      if (!target || typeof target !== 'object' || Boolean(target.dir) === Boolean(target.agentId))
        throw new Error('Invalid skill target.')
      if (target.dir && !pickedDirectories.delete(target.dir))
        throw new Error('Choose the installation directory in Settings first.')
      const skillsDir = target.dir ?? agentTarget(target.agentId!)?.skillsDir
      if (!skillsDir) throw new Error('unknown skill target')
      if (target.dir && !isInstallableSkillDir(skillsDir, vouchedSkillDirs())) {
        throw new Error('unknown skill target')
      }
      return install([skillsDir], target.replace === true)[0]!
    },
  )

  handle(INTEGRATIONS_CHANNELS.sweepLegacySkillCopies, (): LegacySweepResult => {
    const l = ledger()
    // without the current copy the legacy ones are all the user has
    if (!currentSkillInstalled(l)) {
      throw new Error('the shared .agents copy is not installed yet')
    }
    const sweep = sweepLegacySkillCopies(l)
    if (sweep.removed.length) saveLedger(l)
    return sweep
  })

  handle(INTEGRATIONS_CHANNELS.uninstallSkill, (_e, agentId: AgentId): SkillInstallState => {
    const target = agentTarget(agentId)
    if (!target) throw new Error('unknown skill target')
    const l = ledger()
    uninstallSkillBatch([target.skillsDir], l, saveLedger)
    return stateOf(target.skillsDir)
  })

  // dialog titles come from the renderer, which owns the UI language
  handle(INTEGRATIONS_CHANNELS.pickSkillDir, async (_e, title: string): Promise<string | null> => {
    const opts: Electron.OpenDialogOptions = {
      title: String(title ?? ''),
      properties: ['openDirectory', 'createDirectory'],
    }
    const win = deps.window()
    const r = await (win ? dialog.showOpenDialog(win, opts) : dialog.showOpenDialog(opts))
    const picked = r.canceled ? null : (r.filePaths[0] ?? null)
    pickedSkillDir = picked
    if (picked) pickedDirectories.add(picked)
    return picked
  })

  handle(INTEGRATIONS_CHANNELS.saveSkillZip, async (_e, title: string): Promise<string | null> => {
    const skill = bundled()
    const opts: Electron.SaveDialogOptions = {
      title: String(title ?? ''),
      defaultPath: join(app.getPath('downloads'), `bigdogoffice-skill-${skill.version}.zip`),
      filters: [{ name: 'ZIP', extensions: ['zip'] }],
    }
    const win = deps.window()
    const r = await (win ? dialog.showSaveDialog(win, opts) : dialog.showSaveDialog(opts))
    if (r.canceled || !r.filePath) return null
    writeFileSync(r.filePath, await buildSkillZip(skill))
    return r.filePath
  })

  handle(INTEGRATIONS_CHANNELS.copyText, (_e, text: string): void => {
    if (typeof text === 'string' && text.length <= 16_384) clipboard.writeText(text)
  })
  handle(INTEGRATIONS_CHANNELS.installCli, () => {
    if (isEphemeralInstall(process.resourcesPath, process.env))
      throw new Error('Move the application to a permanent folder before configuring the CLI.')
    const launcher = join(
      deps.cliDir,
      process.platform === 'win32' ? 'bigdogoffice.cmd' : 'bigdogoffice',
    )
    const result = installCliLink({ launcher })
    rememberLauncher()
    return result
  })

  ipcMain.handle(INTEGRATIONS_CHANNELS.listSkills, async (): Promise<FoundSkill[]> =>
    usableSkills(app.getPath('userData')),
  )

  ipcMain.handle(INTEGRATIONS_CHANNELS.removeSkill, (_e, name: string): void => {
    removeSkill(name, app.getPath('userData'))
  })

  ipcMain.handle(
    INTEGRATIONS_CHANNELS.listRecommendedSkills,
    async (): Promise<RecommendedSkill[]> =>
      recommendedSkills(deps.recommendedSkillsDir, app.getPath('userData')),
  )

  ipcMain.handle(INTEGRATIONS_CHANNELS.installRecommendedSkill, (_e, name: unknown): FoundSkill => {
    if (typeof name !== 'string') throw new Error('unknown skill')
    return installRecommendedSkill(name, deps.recommendedSkillsDir, app.getPath('userData'))
  })

  ipcMain.handle(INTEGRATIONS_CHANNELS.skillBody, (_e, path: string): string => {
    // the path came from the renderer, so it is only a file we just listed
    const roots = [skillsRoot(app.getPath('userData')), deps.recommendedSkillsDir]
    if (!roots.some((root) => isKnownSkillPath(path, root))) {
      throw new Error('unknown skill')
    }
    return readSkillBody(path)
  })

  // the only writes: a person pressed Import and picked something in a dialog
  // this process owns, so the source path never comes from the renderer
  const pick = async (opts: Electron.OpenDialogOptions): Promise<string | null> => {
    const win = deps.window()
    const r = await (win ? dialog.showOpenDialog(win, opts) : dialog.showOpenDialog(opts))
    return r.canceled ? null : (r.filePaths[0] ?? null)
  }

  ipcMain.handle(
    INTEGRATIONS_CHANNELS.importSkillFolder,
    async (_e, title: string): Promise<FoundSkill | null> => {
      const dir = await pick({ title: String(title ?? ''), properties: ['openDirectory'] })
      return dir ? importSkillDir(dir, app.getPath('userData')) : null
    },
  )

  ipcMain.handle(
    INTEGRATIONS_CHANNELS.importSkillZip,
    async (_e, title: string): Promise<FoundSkill | null> => {
      const file = await pick({
        title: String(title ?? ''),
        properties: ['openFile'],
        filters: [{ name: 'Skill package', extensions: ['zip', 'md'] }],
      })
      if (!file) return null
      return /\.md$/i.test(file)
        ? importSkillMd(file, app.getPath('userData'))
        : importSkillZip(file, app.getPath('userData'))
    },
  )
}

function cliVersion(packageJson: string, appVersion?: string): string {
  try {
    return (
      bundledCliVersionFor(JSON.parse(readFileSync(packageJson, 'utf-8')).version, appVersion) ?? ''
    )
  } catch {
    return ''
  }
}

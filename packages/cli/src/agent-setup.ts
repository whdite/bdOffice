import { execFile } from 'node:child_process'
import { existsSync } from 'node:fs'
import { isAbsolute, join, resolve } from 'node:path'
import {
  compareVersions,
  detectAgents,
  installSkillBatch,
  readInstallState,
  resolveSkillTarget,
  type AgentId,
  type BundledSkill,
  type SkillInstallState,
  type SkillLedger,
} from './agent-skills'
import { configureUserCli, type InstallOutcome, type InstallStatus } from './install'
import {
  cliLauncherName,
  inspectLauncherDiscovery,
  skillHome,
  writeLauncherFile,
  type LauncherDiscovery,
} from './launcher-discovery'
import { checkOrcaSkill, type OrcaSkillCheck } from './orca-discovery'

import {
  applyMcp,
  bundledMcpLaunch,
  featuredIds,
  FEATURED_AGENTS,
  mcpProfile,
  planMcp,
  type FeaturedAgentId,
  type McpReport,
  type McpTarget,
  type McpSetupDependencies,
  type SetupMode,
} from './agent-mcp-setup'
import type { ConfirmOrca } from './orca-mcp'
export {
  bundledMcpLaunch,
  FEATURED_AGENTS,
  isFeatured,
  orcaMcpStatus,
  removeRegisteredMcp,
  type FeaturedAgentId,
  type McpTarget,
  type SetupMode,
} from './agent-mcp-setup'
export type { OrcaGrant } from './orca-mcp'
export { probeMcp, type McpProbe } from './mcp-probe'

export interface SetupProfile {
  id: FeaturedAgentId
  label: string
  detected: boolean
  targetId: AgentId
  state: SkillInstallState
  mcp?: McpTarget
}
export interface SetupTarget {
  id: AgentId
  readers: AgentId[]
  path: string
  detected: boolean
  status: SkillInstallState['status']
  action: 'install' | 'update' | 'keep' | 'protected'
  verified: boolean
}
export type SetupIssue =
  | 'no_targets'
  | 'protected'
  | 'missing_cli'
  | 'temporary_cli'
  | 'invalid_cli'
  | 'old_cli'
  | 'skill_write'
  | 'custom_launcher'
  | 'launcher_write'
  | 'path_shadowed'
  | 'path_unavailable'
  | 'path_pending'
  | 'orca_unconfirmed'
  | 'mcp_check'
  | 'mcp_incomplete'
export interface SetupReport {
  status: 'preview' | 'ready' | 'partial' | 'blocked'
  issues: SetupIssue[]
  targets: SetupTarget[]
  cli: {
    version?: string
    verified: boolean
    launcher: LauncherDiscovery
    pathStatus: InstallStatus | 'skipped'
    pathReady: boolean
    pathHint?: string
  }
  orca?: OrcaSkillCheck
  mode: SetupMode
  mcp?: McpReport
}

export interface SetupOptions {
  env: NodeJS.ProcessEnv
  cliDir: string
  skill: BundledSkill
  ledger: SkillLedger
  saveLedger: (next: SkillLedger) => void
  channel: 'cli' | 'app'
  dryRun?: boolean
  mode?: SetupMode
  confirmOrca?: ConfirmOrca
  assertWrite?: (path: string) => void
}
export interface SetupDependencies extends McpSetupDependencies {
  verify: (dir: string, env: NodeJS.ProcessEnv) => Promise<string | undefined>
  configure: (launcher: string, env: NodeJS.ProcessEnv, write: boolean) => Promise<InstallOutcome>
  orca: (env: NodeJS.ProcessEnv) => Promise<OrcaSkillCheck>
}

export function featuredProfiles(
  skill: BundledSkill,
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  cliDir?: string,
): SetupProfile[] {
  const labels: Record<FeaturedAgentId, string> = {
    'claude-code': 'Claude Code',
    codex: 'Codex',
    orca: 'Orca',
    opencode: 'OpenCode',
    workbuddy: 'WorkBuddy',
  }
  const home = skillHome(env)
  const launch = cliDir ? bundledMcpLaunch(cliDir) : undefined
  const states = new Map<string, SkillInstallState>()
  return FEATURED_AGENTS.map((id) => {
    const { target, detected } = resolveSkillTarget(id, env, home)!
    const state = states.get(target.skillsDir) ?? readInstallState(target.skillsDir, skill, ledger)
    states.set(target.skillsDir, state)
    return {
      id,
      label: labels[id],
      detected,
      targetId: target.id,
      state,
      ...(launch ? { mcp: mcpProfile(id, launch, env) } : {}),
    }
  })
}

// Probe our own packaged bundle with the same runtime used by the shipped
// launcher. No shell, PATH lookup, prompt, model or document access.
export async function verifyBundledCli(
  dir: string,
  env: NodeJS.ProcessEnv,
): Promise<string | undefined> {
  const packaged = join(dir, 'bigdogoffice.cjs')
  const bundle = existsSync(packaged) ? packaged : resolve(dir, '..', 'dist', 'bigdogoffice.cjs')
  const clean: NodeJS.ProcessEnv = { ...env, ELECTRON_RUN_AS_NODE: '1', GENOFFICE_AUDIT_LOG: 'off' }
  delete clean.NODE_OPTIONS
  delete clean.NODE_PATH
  return new Promise((done) => {
    execFile(
      process.execPath,
      [bundle, '--version', '--json'],
      {
        cwd: dir,
        env: clean,
        timeout: 10000,
        windowsHide: true,
        shell: false,
        encoding: 'utf8',
        maxBuffer: 16384,
      },
      (err, out) => {
        if (err) return done(undefined)
        try {
          const answer = JSON.parse(out)
          done(
            answer?.status === 'ok' &&
              typeof answer.version === 'string' &&
              /^\d+\.\d+\.\d+(?:[-+].*)?$/.test(answer.version)
              ? answer.version
              : undefined,
          )
        } catch {
          done(undefined)
        }
      },
    )
  })
}
const system: SetupDependencies = {
  verify: verifyBundledCli,
  configure: configureUserCli,
  orca: checkOrcaSkill,
}

function destinations(names: readonly string[], opts: SetupOptions) {
  const { env, skill, ledger } = opts
  const home = skillHome(env)
  const chosen =
    names.length === 1 && names[0] === 'all' ? detectAgents(env, home).map((t) => t.id) : names
  const groups = new Map<string, { dir: string; row: SetupTarget }>()
  for (const name of chosen) {
    const selection = resolveSkillTarget(name, env, home)
    if (!selection) throw new Error('Unknown assistant: ' + name)
    const { reader, target, detected } = selection
    if (!isAbsolute(target.skillsDir)) throw new Error('The skills location must be absolute.')
    const folder = resolve(target.skillsDir)
    const key = process.platform === 'win32' ? folder.toLowerCase() : folder
    const previous = groups.get(key)
    if (previous) {
      if (!previous.row.readers.includes(reader)) previous.row.readers.push(reader)
      previous.row.detected ||= detected
      continue
    }
    const state = readInstallState(folder, skill, ledger)
    const verified = state.status === 'installed' || state.matchesBundle === true
    groups.set(key, {
      dir: folder,
      row: {
        id: target.id,
        readers: [reader],
        detected,
        verified,
        status: state.status,
        path: state.path,
        action: verified
          ? 'keep'
          : state.status === 'missing'
            ? 'install'
            : state.status === 'outdated'
              ? 'update'
              : 'protected',
      },
    })
  }
  return [...groups.values()]
}

/** Single entry point for a named Settings click and CLI "skill setup".
 * Safe skill upgrades share a transaction. If PATH cannot be configured
 * the verified skill and absolute-path fallback remain usable. */
export async function setupAgents(
  names: readonly string[],
  opts: SetupOptions,
  deps: SetupDependencies = system,
): Promise<SetupReport> {
  const { env, cliDir, skill, mode = 'skill' } = opts
  const ids = mode === 'skill' ? [] : featuredIds(names, env)
  const places = mode === 'mcp' ? [] : destinations(mode === 'both' ? ids : names, opts)
  const safe = places.filter(({ row }) => row.action !== 'protected')
  const launcher = inspectLauncherDiscovery(cliDir, env)
  const report: SetupReport = {
    mode,
    status: opts.dryRun ? 'preview' : 'blocked',
    issues: [],
    targets: places.map((p) => p.row),
    cli: { verified: false, launcher, pathStatus: 'skipped', pathReady: launcher.onPath },
    ...(ids.length ? { mcp: planMcp(ids, cliDir, env) } : {}),
  }
  const { issues, cli, mcp } = report
  if (!places.length && !ids.length) issues.push('no_targets')
  if (safe.length !== places.length) issues.push('protected')
  if (!launcher.available) issues.push('missing_cli')
  else if (launcher.ephemeral) issues.push('temporary_cli')
  if ((!safe.length && !mcp) || !launcher.available || launcher.ephemeral) return report
  for (const { row } of safe) if (!row.verified) opts.assertWrite?.(row.path)
  if (safe.length && (launcher.state === 'missing' || launcher.state === 'stale'))
    opts.assertWrite?.(launcher.file)
  for (const row of mcp?.targets ?? [])
    if (row.file && row.action === 'register') opts.assertWrite?.(row.file)
  if (opts.dryRun) return report
  const version = await deps.verify(cliDir, env).catch(() => undefined)
  if (!version) {
    issues.push('invalid_cli')
    return report
  }
  cli.version = version
  cli.verified = true
  const min = /^\s+cli:\s*['"]?>=\s*(\d+\.\d+\.\d+)/m.exec(skill.text)?.[1]
  if (safe.length) {
    if (min && compareVersions(version, min) < 0) issues.push('old_cli')
    else await applySkills(safe, names, opts, report, deps)
  }
  if (mcp) {
    await applyMcp(mcp, opts, deps)
    if (opts.channel === 'app') for (const target of mcp.targets) delete target.grant
    if (mcp.probe && mcp.probe.state !== 'ready') issues.push('mcp_check')
    else if (mcp.targets.some((t) => t.status !== 'registered')) issues.push('mcp_incomplete')
  }
  const someReady =
    report.targets.some((t) => t.verified) ||
    (mcp?.probe?.state === 'ready' && mcp.targets.some((t) => t.status === 'registered'))
  report.status = issues.length ? (someReady ? 'partial' : 'blocked') : 'ready'
  return report
}

async function applySkills(
  safe: ReturnType<typeof destinations>,
  names: readonly string[],
  opts: SetupOptions,
  report: SetupReport,
  deps: SetupDependencies,
) {
  const { env, cliDir, ledger, skill } = opts
  const { cli, issues } = report
  try {
    installSkillBatch(
      safe.map((s) => s.dir),
      skill,
      ledger,
      opts.channel,
      opts.saveLedger,
    )
    for (const { row, dir } of safe) {
      const state = readInstallState(dir, skill, ledger)
      row.status = state.status
      row.verified = state.status === 'installed' || state.matchesBundle === true
      if (!row.verified) throw new Error('Skill verification failed.')
    }
  } catch {
    issues.push('skill_write')
    return
  }

  // Re-read after asynchronous probing. Preserve working custom installations
  // and linked or invalid records even if they appeared during setup.
  cli.launcher = inspectLauncherDiscovery(cliDir, env)
  if (['unsafe', 'other'].includes(cli.launcher.state)) {
    issues.push('custom_launcher')
  } else {
    try {
      if (cli.launcher.state !== 'current') writeLauncherFile(cli.launcher.file, cliDir)
      cli.launcher = inspectLauncherDiscovery(cliDir, env)
      if (cli.launcher.state !== 'current') issues.push('launcher_write')
    } catch {
      issues.push('launcher_write')
    }
    if (cli.launcher.onPath) {
      cli.pathReady = true
      cli.pathStatus = 'present'
    } else if (cli.launcher.shadowed) {
      cli.pathReady = false
      issues.push('path_shadowed')
    } else {
      const userEnv = { ...env, HOME: skillHome(env) }
      try {
        const result = await deps.configure(join(cliDir, cliLauncherName), userEnv, true)
        cli.pathStatus = result.status
        if (result.pathHint) cli.pathHint = result.pathHint
        cli.pathReady =
          (result.status === 'linked' || result.status === 'present') && !result.pathHint
        if (!cli.pathReady) issues.push(result.pathHint ? 'path_pending' : 'path_unavailable')
      } catch {
        issues.push('path_unavailable')
      }
    }
  }
  const requestedOrca =
    safe.some(({ row }) => row.readers.includes('orca')) ||
    (names.includes('all') &&
      safe.some(({ row }) => row.id === 'agents') &&
      resolveSkillTarget('orca', env, skillHome(env))?.detected)
  if (requestedOrca) {
    report.orca = await deps
      .orca(env)
      .catch(() => ({ state: 'unavailable' as const, shared: false, sources: [] }))
    if (!report.orca.shared) issues.push('orca_unconfirmed')
  }
}

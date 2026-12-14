import { existsSync, lstatSync } from 'node:fs'
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { agentPresent, resolveSkillTarget } from './agent-skills'
import {
  mcpConfigFile,
  mcpSnippet,
  readMcpEntry,
  removeMcpEntry,
  writeMcpEntry,
  type McpEntryStatus,
} from './agent-mcp'
import { cliLauncherName, skillHome } from './launcher-discovery'
import { mcpLaunchFromLauncher, type McpLaunch } from './mcp-launch'
import { probeMcp, type McpProbe } from './mcp-probe'
import {
  inspectOrcaMcp,
  registerOrcaMcp,
  type ConfirmOrca,
  type OrcaGrant,
  type OrcaRegistration,
} from './orca-mcp'

export const FEATURED_AGENTS = ['claude-code', 'codex', 'orca', 'opencode', 'workbuddy'] as const
export type FeaturedAgentId = (typeof FEATURED_AGENTS)[number]
export type SetupMode = 'skill' | 'mcp' | 'both'

export interface McpTarget {
  id: FeaturedAgentId
  file?: string
  status: McpEntryStatus | OrcaRegistration['status'] | 'unchecked'
  action: 'register' | 'keep' | 'review' | 'check' | 'registered' | 'removed'
  snippet: string
  grant?: OrcaGrant
}
export interface McpReport {
  probe?: McpProbe
  targets: McpTarget[]
}
export interface McpSetupDependencies {
  probe?: typeof probeMcp
  registerOrca?: (
    launch: McpLaunch,
    env: NodeJS.ProcessEnv,
    confirm?: ConfirmOrca,
  ) => Promise<OrcaRegistration>
}
export function isFeatured(id: unknown): id is FeaturedAgentId {
  return typeof id === 'string' && FEATURED_AGENTS.includes(id as FeaturedAgentId)
}
export function featuredIds(names: readonly string[], env: NodeJS.ProcessEnv): FeaturedAgentId[] {
  const home = skillHome(env)
  if (names.length === 1 && names[0] === 'all')
    return FEATURED_AGENTS.filter((id) => agentPresent(id, env, home))
  return [
    ...new Set(
      names.map((name) => {
        const id = resolveSkillTarget(name, env, home)?.reader
        if (!isFeatured(id)) throw new Error('Unsupported MCP setup target.')
        return id
      }),
    ),
  ]
}

export function bundledMcpLaunch(cliDir: string) {
  return mcpLaunchFromLauncher(join(cliDir, cliLauncherName), {
    platform: process.platform,
    exists: existsSync,
  })
}

// For automatic editing reject links, devices, large files and ambiguous
// roots. They can still be configured with the per-client copyable snippet.
function editable(file: string, env: NodeJS.ProcessEnv) {
  if (!isAbsolute(file) || /[\0\r\n]/.test(file)) return false
  const home = resolve(skillHome(env))
  const rel = relative(home, file)
  const outside = isAbsolute(rel) || rel === '..' || rel.startsWith('..' + sep)
  if (env.GENOFFICE_HOME && outside) return false
  try {
    const stat = lstatSync(file, { throwIfNoEntry: false })
    if (stat && (!stat.isFile() || stat.nlink > 1 || stat.size > 8 * 1024 * 1024)) return false
    let dir = dirname(file)
    while (dir !== home) {
      const info = lstatSync(dir, { throwIfNoEntry: false })
      if (info && !info.isDirectory()) return false
      const next = dirname(dir)
      if (outside || dir === next) break
      dir = next
    }
    return true
  } catch {
    return false
  }
}
export function mcpProfile(
  id: FeaturedAgentId,
  launch: McpLaunch,
  env: NodeJS.ProcessEnv,
): McpTarget {
  const snippet = mcpSnippet(id, launch)
  if (id === 'orca') return { id, status: 'unchecked', action: 'check', snippet }
  const file = mcpConfigFile(id, { env, home: skillHome(env) })!
  const status = editable(file, env) ? readMcpEntry(id, file, launch).status : 'manual'
  return {
    id,
    file,
    status,
    snippet,
    action: status === 'registered' ? 'keep' : status === 'absent' ? 'register' : 'review',
  }
}

export async function orcaMcpStatus(
  cliDir: string,
  env: NodeJS.ProcessEnv = process.env,
): Promise<McpTarget> {
  const row = mcpProfile('orca', bundledMcpLaunch(cliDir), env)
  const { status } = await inspectOrcaMcp(env)
  return {
    ...row,
    status,
    action: status === 'registered' ? 'keep' : status === 'absent' ? 'register' : 'review',
  }
}

export function removeRegisteredMcp(
  id: Exclude<FeaturedAgentId, 'orca'>,
  cliDir: string,
  env: NodeJS.ProcessEnv = process.env,
): McpTarget {
  const launch = bundledMcpLaunch(cliDir)
  const row = mcpProfile(id, launch, env)
  if (!row.file || row.status !== 'registered') return row
  removeMcpEntry(id, row.file)
  const next = mcpProfile(id, launch, env)
  return { ...next, action: next.status === 'absent' ? 'removed' : 'review' }
}

export function planMcp(ids: FeaturedAgentId[], cliDir: string, env: NodeJS.ProcessEnv): McpReport {
  const launch = bundledMcpLaunch(cliDir)
  return { targets: ids.map((id) => mcpProfile(id, launch, env)) }
}

export async function applyMcp(
  report: McpReport,
  opts: {
    cliDir: string
    env: NodeJS.ProcessEnv
    confirmOrca?: ConfirmOrca
    assertWrite?: (file: string) => void
  },
  deps: McpSetupDependencies = {},
) {
  const { cliDir, env } = opts
  const launch = bundledMcpLaunch(cliDir)
  if (!report.targets.some((t) => t.action !== 'review')) return
  report.probe = await (deps.probe ?? probeMcp)(launch, env).catch(() => ({
    state: 'start_failed' as const,
    tools: 0,
  }))
  if (report.probe.state !== 'ready') return
  // Write independent user configurations first. A later Orca consent or a
  // malformed file must not block the remaining hosts.
  for (const row of report.targets) {
    if (row.id === 'orca' || row.action === 'review') continue
    try {
      const now = mcpProfile(row.id, launch, env)
      if (!now.file || now.file !== row.file) {
        row.status = 'manual'
        row.action = 'review'
        continue
      }
      if (now.status !== 'absent') {
        Object.assign(row, now)
        continue
      }
      opts.assertWrite?.(now.file)
      writeMcpEntry(now.id, now.file, launch)
      const after = mcpProfile(now.id, launch, env)
      Object.assign(row, after, { action: after.status === 'registered' ? 'registered' : 'review' })
      if (after.status === 'absent') row.status = 'failed'
    } catch {
      row.status = 'failed'
      row.action = 'review'
    }
  }
  const orca = report.targets.find((t) => t.id === 'orca')
  if (orca) {
    const result = await (deps.registerOrca ?? registerOrcaMcp)(
      launch,
      env,
      opts.confirmOrca,
    ).catch(() => ({ status: 'failed' as const }))
    Object.assign(orca, result, {
      action: result.status === 'registered' ? 'registered' : 'review',
    })
  }
}

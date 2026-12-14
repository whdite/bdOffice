import { execFile } from 'node:child_process'
import {
  mkdtempSync,
  writeFileSync,
  readFileSync,
  unlinkSync,
  rmdirSync,
  readdirSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { findOrcaCli, localOrcaEnvironment } from './orca-discovery'
import type { McpLaunch } from './mcp-launch'

const PLUGIN = 'local.bigdogoffice-mcp'
const VERSION = '1.0.0'
const NAME = 'BigDogOffice MCP'

export function orcaManifest(launch: McpLaunch) {
  return {
    manifestVersion: 2,
    execution: 'declarative',
    id: 'bigdogoffice-mcp',
    name: NAME,
    version: VERSION,
    engines: { orca: '>=1.4.276' },
    capabilities: [],
    contributes: { mcpServers: [{ name: 'bigdogoffice', ...launch }] },
  }
}

export interface OrcaGrant {
  plugin: string
  version: string
  launch: McpLaunch
  fingerprint: string
}
export type ConfirmOrca = (grant: OrcaGrant) => Promise<boolean>
export type OrcaRegistration = {
  status:
    | 'absent'
    | 'registered'
    | 'occupied'
    | 'unavailable'
    | 'approval'
    | 'disabled'
    | 'manual'
    | 'failed'
  grant?: OrcaGrant
}
type Json = Record<string, unknown>
function object(value: unknown): Json {
  return value && typeof value === 'object' && !Array.isArray(value) ? (value as Json) : {}
}
export type OrcaRequest = (args: string[], env: NodeJS.ProcessEnv) => Promise<Json>

/** Local machine only. Do not pass account credentials or inherit a remote
 * Orca terminal, and never run a command returned by another process. */
const invoke: OrcaRequest = async (args, env) => {
  // An isolated profile must not fall through to the signed-in desktop host.
  if (env.GENOFFICE_HOME || env.GENOFFICE_E2E === '1') return {}
  const bin = findOrcaCli(env)
  if (!bin) return {}
  return new Promise((done) => {
    execFile(
      bin,
      [...args, '--environment', 'local', '--json'],
      {
        env: localOrcaEnvironment(env),
        windowsHide: true,
        shell: false,
        cwd: dirname(bin),
        encoding: 'utf8',
        timeout: 10000,
        maxBuffer: 2 * 1024 * 1024,
      },
      (error, stdout) => {
        try {
          const reply = object(JSON.parse(stdout))
          done(error && reply.ok !== false ? {} : reply)
        } catch {
          done({})
        }
      },
    )
  })
}

const commandLine = (launch: McpLaunch) => [launch.command, ...launch.args].join(' ')

export async function inspectOrcaMcp(
  env: NodeJS.ProcessEnv,
  run = invoke,
): Promise<OrcaRegistration> {
  const reply = await run(['mcp', 'list'], env)
  const servers = object(reply.result).servers
  if (reply.ok !== true || !Array.isArray(servers)) return { status: 'unavailable' }
  const entries = servers
    .map(object)
    .filter((row) => row.name === 'bigdogoffice' || row.pluginKey === PLUGIN)
  if (!entries.length) return { status: 'absent' }
  const item = entries[0]!
  // Orca deliberately redacts commands. Only a matching plugin key and
  // local transport prove ownership. A hand-written namesake stays untouched.
  if (
    entries.length !== 1 ||
    item.name !== 'bigdogoffice' ||
    item.transport !== 'command' ||
    item.pluginKey !== PLUGIN
  )
    return { status: 'occupied' }
  if (item.enabledForNewWorkspaces === false && item.enabledWorkspaceCount === 0)
    return { status: 'disabled' }
  return { status: 'registered' }
}

function exactApproval(error: Json, launch: McpLaunch): OrcaGrant | undefined {
  const data = object(error.data)
  const grants = object(data.grants)
  const contributions = grants.contributions
  const fingerprint = data.approvalFingerprint
  if (
    error.code !== 'approval_required' ||
    data.pluginKey !== PLUGIN ||
    data.version !== VERSION ||
    data.name !== NAME ||
    data.action !== 'install' ||
    typeof fingerprint !== 'string' ||
    !/^ap1-[a-f0-9]{32}$/.test(fingerprint) ||
    grants.execution !== 'declarative' ||
    !Array.isArray(grants.capabilities) ||
    grants.capabilities.length ||
    (grants.replacements !== undefined &&
      (!Array.isArray(grants.replacements) || grants.replacements.length)) ||
    !Array.isArray(contributions) ||
    contributions.length !== 1
  )
    return
  const item = object(contributions[0])
  if (
    item.kind !== 'mcpServers' ||
    item.name !== 'bigdogoffice' ||
    item.detail !== commandLine(launch)
  )
    return
  return { plugin: PLUGIN, version: VERSION, launch, fingerprint }
}

/** Orca has no file-based user API for its host list. Use its local
 * declarative plugin installer. Never touch its internal settings or
 * enable the plugin system. Confirm the exact host-supplied grant once. */
export async function registerOrcaMcp(
  launch: McpLaunch,
  env: NodeJS.ProcessEnv,
  confirm?: ConfirmOrca,
  run = invoke,
): Promise<OrcaRegistration> {
  const before = await inspectOrcaMcp(env, run)
  if (before.status !== 'absent') return before
  const plugins = await run(['plugin', 'list'], env)
  const list = object(plugins.result).plugins
  if (plugins.ok !== true || !Array.isArray(list))
    return {
      status: object(plugins.error).code === 'plugin_system_disabled' ? 'disabled' : 'manual',
    }
  // An existing, possibly disabled plugin is controlled by the user.
  if (list.some((p) => object(p).pluginKey === PLUGIN || object(p).key === PLUGIN))
    return { status: 'occupied' }
  const folder = mkdtempSync(join(tmpdir(), 'bigdogoffice-orca-'))
  const file = join(folder, 'orca-plugin.json')
  const content = JSON.stringify(orcaManifest(launch), null, 2) + '\n'
  try {
    writeFileSync(file, content, { flag: 'wx', mode: 0o600 })
    const args = ['plugin', 'install', folder]
    let reply = await run(args, env)
    if (!reply.ok) {
      const error = object(reply.error)
      if (error.code === 'plugin_system_disabled') return { status: 'disabled' }
      const grant = exactApproval(error, launch)
      if (!grant) return { status: 'manual' }
      if (!confirm || !(await confirm(grant))) return { status: 'approval', grant }
      if (readFileSync(file, 'utf8') !== content || readdirSync(folder).length !== 1)
        return { status: 'failed' }
      reply = await run([...args, '--approve', grant.fingerprint], env)
    }
    if (reply.ok !== true) return { status: 'failed' }
    // The host publishes plugin contributions asynchronously.
    for (const delay of [0, 200, 600]) {
      if (delay) await new Promise((done) => setTimeout(done, delay))
      const checked = await inspectOrcaMcp(env, run)
      if (checked.status !== 'absent') return checked
    }
    return { status: 'failed' }
  } finally {
    try {
      unlinkSync(file)
      rmdirSync(folder)
    } catch {
      /* only our own manifest is ever removed */
    }
  }
}

import { execFile } from 'node:child_process'
import { accessSync, constants, statSync } from 'node:fs'
import { delimiter, dirname, isAbsolute, join, resolve } from 'node:path'
import { skillHome } from './launcher-discovery'

export interface OrcaSkillCheck {
  state: 'recognized' | 'provider-only' | 'missing' | 'unavailable' | 'not-installed' | 'timeout'
  shared: boolean
  sources: string[]
}

function empty(state: OrcaSkillCheck['state']): OrcaSkillCheck {
  return { state, shared: false, sources: [] }
}

/** Filter to our own home registrations. Project copies, another agent's
 * plugin cache and unrelated skill descriptions must not be disclosed. */
export function orcaSkillResult(raw: string): OrcaSkillCheck {
  let reply: unknown
  try {
    reply = JSON.parse(raw)
  } catch {
    return empty('unavailable')
  }
  const data = reply as { ok?: boolean; result?: { skills?: unknown[] } }
  if (data?.ok !== true || !Array.isArray(data.result?.skills)) return empty('unavailable')
  const sources = new Set<string>()
  let shared = false
  for (const item of data.result.skills) {
    if (!item || typeof item !== 'object') continue
    const row = item as Record<string, unknown>
    if (row.name !== 'bigdogoffice' || row.sourceKind !== 'home') continue
    // The generic "agent-skills" provider can also mean Antigravity.
    const label = row.sourceLabel
    if (label === 'Agent skills home' || label === '.agents/skills') {
      shared = true
      sources.add('Agent Skills')
    } else if (label === 'Claude Code home') sources.add('Claude Code')
    else if (label === 'Codex home') sources.add('Codex')
    else if (label === 'Antigravity home' || label === 'Antigravity CLI home')
      sources.add('Antigravity')
    else sources.add('Other')
  }
  return {
    state: shared ? 'recognized' : sources.size ? 'provider-only' : 'missing',
    shared,
    sources: [...sources],
  }
}

/** Resolve a native executable on the execution host. Never use cmd.exe,
 * arbitrary shell syntax, relative PATH entries or Linux's Orca screen reader. */
export function findOrcaCli(env: NodeJS.ProcessEnv): string | undefined {
  const win = process.platform === 'win32'
  const command =
    env.ORCA_CLI_COMMAND ||
    (env.ORCA_DEV_REPO_ROOT ? 'orca-dev' : process.platform === 'linux' ? 'orca-ide' : 'orca')
  const binary = win && !command.toLowerCase().endsWith('.exe') ? command + '.exe' : command
  const home = skillHome(env)
  const dirs = (env.PATH ?? env.Path ?? '')
    .split(delimiter)
    .map((p) => p.trim().replace(/^"(.*)"$/, '$1'))
    .filter((p) => p && isAbsolute(p) && resolve(p) !== process.cwd())
  if (!env.ORCA_CLI_COMMAND && !env.ORCA_DEV_REPO_ROOT) {
    if (win)
      dirs.push(
        join(
          env.LOCALAPPDATA || join(home, 'AppData', 'Local'),
          'Programs',
          'orca',
          'resources',
          'bin',
        ),
      )
    else if (process.platform === 'darwin')
      dirs.push(
        '/Applications/Orca.app/Contents/Resources/bin',
        join(home, 'Applications/Orca.app/Contents/Resources/bin'),
      )
    else dirs.push('/usr/local/bin', join(home, '.local', 'bin'))
  }
  if (!isAbsolute(binary) && !/^(orca|orca-dev|orca-ide)(\.exe)?$/i.test(binary)) return
  const candidates = isAbsolute(binary) ? [binary] : dirs.map((d) => join(d, binary))
  return candidates.find((p) => {
    try {
      if (win && !/[/\\](?:orca|orca-dev|orca-ide)\.exe$/i.test(p)) return false
      if (!win && !/\/(?:orca|orca-dev|orca-ide)$/.test(p)) return false
      if (!statSync(p).isFile()) return false
      accessSync(p, constants.X_OK)
      return true
    } catch {
      return false
    }
  })
}

/** Runs only for an explicit "Check Orca" action. The command is fixed,
 * local-only, bounded, read-only and never starts an agent or shares a skill. */
export async function checkOrcaSkill(
  env: NodeJS.ProcessEnv = process.env,
): Promise<OrcaSkillCheck> {
  const bin = findOrcaCli(env)
  if (!bin) return empty('not-installed')
  const childEnv = localOrcaEnvironment(env)
  return new Promise((resolve) => {
    execFile(
      bin,
      ['skills', 'installed', '--environment', 'local', '--json'],
      {
        env: childEnv,
        windowsHide: true,
        shell: false,
        cwd: dirname(bin),
        timeout: 6500,
        maxBuffer: 4 * 1024 * 1024,
        encoding: 'utf8',
      },
      (error, stdout) => {
        if (error) resolve(empty(error.killed ? 'timeout' : 'unavailable'))
        else resolve(orcaSkillResult(stdout))
      },
    )
  })
}

/** Exclude remote session selectors, pairing codes, credentials and Node injection flags. */
export function localOrcaEnvironment(env: NodeJS.ProcessEnv) {
  const childEnv: NodeJS.ProcessEnv = {}
  for (const key of [
    'HOME',
    'USERPROFILE',
    'SystemRoot',
    'WINDIR',
    'TEMP',
    'TMP',
    'TMPDIR',
    'PATH',
    'APPDATA',
    'LOCALAPPDATA',
    'XDG_CONFIG_HOME',
    'XDG_RUNTIME_DIR',
    'XDG_DATA_HOME',
    'LANG',
    'LC_ALL',
  ]) {
    if (env[key]) childEnv[key] = env[key]
  }
  return childEnv
}

import { execFile, spawnSync } from 'node:child_process'
import {
  accessSync,
  constants,
  existsSync,
  lstatSync,
  mkdirSync,
  readlinkSync,
  realpathSync,
  symlinkSync,
  unlinkSync,
} from 'node:fs'
import { basename, dirname, isAbsolute, join, resolve, win32, posix, normalize } from 'node:path'

/**
 * Making `bigdogoffice` reachable from a terminal. The launcher ships inside the app
 * (Resources/cli/bigdogoffice, or bigdogoffice.cmd on Windows); nothing at install time puts
 * it on PATH for the dmg. Installation is an explicit Settings or CLI action.
 * `inspectCliLink` reports the same states without writing anything.
 */
export interface InstallOptions {
  /** absolute path of the launcher to expose */
  launcher: string
  platform?: NodeJS.Platform
  /** directories to try, first writable wins (defaults per platform) */
  candidateDirs?: string[]
  env?: NodeJS.ProcessEnv
  /** test seam for the Windows registry edit */
  runPowerShell?: (script: string) => { ok: boolean; stdout: string }
}

export type InstallStatus =
  'linked' | 'present' | 'missing' | 'unwritable' | 'occupied' | 'unsupported'

export interface InstallOutcome {
  status: InstallStatus
  /** where the link or PATH entry lives (or would live) */
  location?: string
  /** what a person can run to finish the job when the app could not */
  manual?: string
  /** the link landed in a directory the current shell does not search; this line adds it */
  pathHint?: string
}

/**
 * `/usr/local/bin` is on every login shell's PATH and on the PATH GUI apps
 * inherit, so it is the target even when it does not exist yet: a missing
 * directory is reported as unwritable (creating it needs root), not skipped.
 * When it is not writable the user's own bin dir takes the link, so a
 * non-admin install still gets a `bigdogoffice` command.
 *
 * The Homebrew prefix is never a candidate (bigdogoffice#1914): `/opt/homebrew/bin` on
 * Apple Silicon, `/usr/local/bin` on an Intel Mac with a classic install,
 * `/home/linuxbrew/.linuxbrew/bin` on Linux. Homebrew manages and tracks that
 * directory itself; a link we leave there is untracked by brew, dangles once
 * the app is removed, and comes back on the next launch. Homebrew declined
 * three cask PRs over exactly this. The prefix is detected at run time
 * (`$HOMEBREW_PREFIX`, else a `bin/brew` under the usual roots) so a machine
 * without Homebrew keeps `/usr/local/bin`.
 *
 * A user who wants it there anyway still can: `ln -sf "$(dirname "$(which
 * bigdogoffice)")/bigdogoffice" "$(brew --prefix)/bin/bigdogoffice"`. What is removed
 * is the uninvited write, not the possibility.
 */
export function defaultCandidateDirs(
  platform: NodeJS.Platform,
  env: NodeJS.ProcessEnv = process.env,
  exists: (path: string) => boolean = existsSync,
): string[] {
  if (platform !== 'darwin' && platform !== 'linux') return []
  const brew = new Set(homebrewBinDirs(platform, env, exists).map(normalize))
  return ['/usr/local/bin', ...userBinDirs(env)].filter((d) => !brew.has(normalize(d)))
}

const HOMEBREW_ROOTS: Record<string, string[]> = {
  darwin: ['/opt/homebrew', '/usr/local'],
  linux: ['/home/linuxbrew/.linuxbrew'],
}

/** `<prefix>/bin` for every Homebrew install this machine has: `$HOMEBREW_PREFIX` plus any usual root holding `bin/brew`. */
export function homebrewBinDirs(
  platform: NodeJS.Platform,
  env: NodeJS.ProcessEnv,
  exists: (path: string) => boolean = existsSync,
): string[] {
  const roots = new Set<string>()
  const fromEnv = env.HOMEBREW_PREFIX?.replace(/\/+$/, '')
  if (fromEnv && isAbsolute(fromEnv)) roots.add(fromEnv)
  for (const root of HOMEBREW_ROOTS[platform] ?? []) {
    if (exists(root.startsWith('/') ? posix.join(root, 'bin', 'brew') : join(root, 'bin', 'brew')))
      roots.add(root)
  }
  return [...roots].map((r) => (r.startsWith('/') ? posix.join(r, 'bin') : join(r, 'bin')))
}

/** `$XDG_BIN_HOME`, then `~/.local/bin`: created on demand because a fresh account rarely has them. */
export function userBinDirs(env: NodeJS.ProcessEnv): string[] {
  const dirs: string[] = []
  if (env.XDG_BIN_HOME && isAbsolute(env.XDG_BIN_HOME)) dirs.push(env.XDG_BIN_HOME)
  if (env.HOME) dirs.push(join(env.HOME, '.local', 'bin'))
  return [...new Set(dirs)]
}

/** Shell line that puts `dir` on PATH, or undefined when the current environment already searches it. */
export function pathHint(dir: string, env: NodeJS.ProcessEnv): string | undefined {
  const entries = (env.PATH ?? '').split(':').map((p) => p.replace(/\/+$/, ''))
  if (entries.includes(dir.replace(/\/+$/, ''))) return undefined
  const home = env.HOME?.replace(/\/+$/, '')
  const shown = home && dir.startsWith(home + '/') ? '$HOME' + dir.slice(home.length) : dir
  return `export PATH="${shown}:$PATH"`
}

export function installCliLink(opts: InstallOptions): InstallOutcome {
  const platform = opts.platform ?? process.platform
  if (platform === 'win32') return installWindowsPath(opts)
  if (platform !== 'darwin' && platform !== 'linux') return { status: 'unsupported' }
  const env = opts.env ?? process.env
  const dirs = opts.candidateDirs ?? defaultCandidateDirs(platform, env)
  const userDirs = new Set(userBinDirs(env))
  const manual = manualCommand(opts.launcher)
  let occupied: string | undefined
  for (const dir of dirs) {
    const link = join(dir, 'bigdogoffice')
    const state = linkState(link, opts.launcher)
    if (state === 'ours' && readlinkSync(link) === opts.launcher) {
      return withPathHint({ status: 'present', location: link }, dir, userDirs, env)
    }
    if (state === 'file' || state === 'foreign') {
      // somebody else's bigdogoffice (a file, or npm's symlink): never clobber it
      occupied = link
      continue
    }
    if (userDirs.has(dir) && !existsSync(dir)) {
      try {
        mkdirSync(dir, { recursive: true })
      } catch {
        continue
      }
    }
    if (!writable(dir)) continue
    try {
      // ours from another install dir, or a dead link nobody can run
      if (state !== 'missing') unlinkSync(link)
      symlinkSync(opts.launcher, link)
      return withPathHint({ status: 'linked', location: link }, dir, userDirs, env)
    } catch {
      continue
    }
  }
  if (occupied) return { status: 'occupied', location: occupied, manual }
  return {
    status: 'unwritable',
    location: join(dirs[0] ?? '/usr/local/bin', 'bigdogoffice'),
    manual,
  }
}

/** Read-only twin of `installCliLink`: what a fresh terminal would find, without changing anything. */
export function inspectCliLink(opts: InstallOptions): InstallOutcome {
  const platform = opts.platform ?? process.platform
  if (platform === 'win32') return inspectWindowsPath(opts)
  if (platform !== 'darwin' && platform !== 'linux') return { status: 'unsupported' }
  const env = opts.env ?? process.env
  const dirs = opts.candidateDirs ?? defaultCandidateDirs(platform, env)
  const userDirs = new Set(userBinDirs(env))
  const manual = manualCommand(opts.launcher)
  let occupied: string | undefined
  // same walk installCliLink does: an occupied name is skipped, the first free writable dir wins
  for (const dir of dirs) {
    const link = join(dir, 'bigdogoffice')
    const state = linkState(link, opts.launcher)
    if (state === 'ours' && readlinkSync(link) === opts.launcher) {
      return withPathHint({ status: 'present', location: link }, dir, userDirs, env)
    }
    if (state === 'file' || state === 'foreign') {
      occupied ??= link
      continue
    }
    if (writable(dir) || (userDirs.has(dir) && creatable(dir))) {
      return withPathHint({ status: 'missing', location: link, manual }, dir, userDirs, env)
    }
  }
  if (occupied) return { status: 'occupied', location: occupied, manual }
  return {
    status: 'unwritable',
    location: join(dirs[0] ?? '/usr/local/bin', 'bigdogoffice'),
    manual,
  }
}

function manualCommand(launcher: string): string {
  return `sudo mkdir -p /usr/local/bin && sudo ln -sf "${launcher}" /usr/local/bin/bigdogoffice`
}

function linkState(
  path: string,
  launcher: string,
): 'missing' | 'ours' | 'dangling' | 'file' | 'foreign' {
  try {
    const st = lstatSync(path)
    if (!st.isSymbolicLink()) return 'file'
    const target = readlinkSync(path)
    if (target === launcher) return 'ours'
    const resolved = isAbsolute(target) ? target : resolve(dirname(path), target)
    if (!existsSync(resolved)) return 'dangling'
    return isOurLauncher(resolved, launcher) ? 'ours' : 'foreign'
  } catch {
    return 'missing'
  }
}

/**
 * A link is ours when it resolves to the launcher we are installing, or to a
 * `bigdogoffice` launcher shipped by another copy of the app (an earlier version,
 * a second install dir): one that has our CLI bundle or the Windows twin beside
 * it. A path that merely ends in `/cli/bigdogoffice` belongs to whoever put it there.
 */
export function isOurLauncher(target: string, launcher: string): boolean {
  let real: string
  try {
    real = realpathSync(target)
  } catch {
    return false
  }
  try {
    if (real === realpathSync(launcher)) return true
  } catch {}
  if (basename(real) !== 'bigdogoffice') return false
  const dir = dirname(real)
  return existsSync(join(dir, 'bigdogoffice.cjs')) || existsSync(join(dir, 'bigdogoffice.cmd'))
}

function writable(dir: string): boolean {
  try {
    accessSync(dir, constants.W_OK)
    return true
  } catch {
    return false
  }
}

/** A missing dir that `mkdir -p` could create: its nearest existing ancestor is writable. */
function creatable(dir: string): boolean {
  let probe = dir
  while (!existsSync(probe)) {
    const parent = dirname(probe)
    if (parent === probe) return false
    probe = parent
  }
  return writable(probe)
}

/** System dirs are on PATH by construction; only a per-user dir may need the shell told about it. */
function withPathHint(
  outcome: InstallOutcome,
  dir: string,
  userDirs: Set<string>,
  env: NodeJS.ProcessEnv,
): InstallOutcome {
  const hint = userDirs.has(dir) ? pathHint(dir, env) : undefined
  return hint ? { ...outcome, pathHint: hint } : outcome
}

/**
 * Windows keeps the launcher's directory on the user PATH. The registry value
 * is read and written unexpanded (REG_EXPAND_SZ) so entries like
 * `%USERPROFILE%\bin` survive, unlike `[Environment]::SetEnvironmentVariable`,
 * which writes back the expanded text. Running processes keep their copy of
 * the environment; the WM_SETTINGCHANGE broadcast makes Explorer reload so
 * terminals opened afterwards see the new PATH.
 */
const WIN_PATH_READ =
  "$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment', $true); " +
  "$p = [string]$key.GetValue('Path', '', 'DoNotExpandEnvironmentNames'); "

// best effort: a locked-down PowerShell may refuse Add-Type, the PATH edit still stands
const WIN_BROADCAST =
  'try { ' +
  'Add-Type -Namespace BigDogOfficePath -Name Native -MemberDefinition \'[DllImport("user32.dll", SetLastError=true, CharSet=CharSet.Auto)] public static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, UIntPtr wParam, string lParam, uint fuFlags, uint uTimeout, out UIntPtr lpdwResult);\'; ' +
  '$r = [UIntPtr]::Zero; ' +
  "[void][BigDogOfficePath.Native]::SendMessageTimeout([IntPtr]0xffff, 0x1A, [UIntPtr]::Zero, 'Environment', 2, 5000, [ref]$r) " +
  '} catch {}; '

function psQuote(text: string): string {
  return `'${text.replace(/'/g, "''")}'`
}

function windowsScript(dir: string, write: boolean): string {
  const read = write
    ? WIN_PATH_READ
    : "$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment'); " +
      "$p = [string]$key.GetValue('Path', '', 'DoNotExpandEnvironmentNames'); "
  // Compare expanded, unquoted names. Write the original value back verbatim
  // plus one directory, without silently expanding other entries.
  const contains = `$matchesDir = @($p -split ';' | ForEach-Object { [Environment]::ExpandEnvironmentVariables($_.Trim().Trim([char]34)).TrimEnd([char]92) }) -contains $dir.TrimEnd([char]92); `
  const head = `$ErrorActionPreference='Stop'; $dir = ${psQuote(dir)}; ` + read + contains
  if (!write) return head + "if ($matchesDir) { 'present' } else { 'missing' }"
  return (
    head +
    "if ($matchesDir) { 'present'; exit 0 }; " +
    "$next = (@($p, $dir) | Where-Object { $_ }) -join ';'; " +
    "$key.SetValue('Path', $next, [Microsoft.Win32.RegistryValueKind]::ExpandString); " +
    "if ($key.GetValue('Path','','DoNotExpandEnvironmentNames') -cne $next) { exit 2 }; $key.Close(); " +
    WIN_BROADCAST +
    "'linked'"
  )
}

function windowsOutcome(dir: string, r: { ok: boolean; stdout: string }): InstallOutcome {
  const manual = `[Environment]::SetEnvironmentVariable('Path', [Environment]::GetEnvironmentVariable('Path','User') + ${psQuote(';' + dir)}, 'User')`
  const status = r.stdout.trim()
  if (!r.ok || !['linked', 'present', 'missing'].includes(status))
    return { status: 'unwritable', location: dir, manual }
  if (status === 'linked' || status === 'present') return { status, location: dir }
  return { status: 'missing', location: dir, manual }
}

function changeWindowsPath(opts: InstallOptions, write: boolean): InstallOutcome {
  const dir = win32.dirname(opts.launcher)
  if (/[;\0\r\n%]/.test(dir)) return { status: 'unsupported', location: dir }
  return windowsOutcome(dir, (opts.runPowerShell ?? runPowerShell)(windowsScript(dir, write)))
}

function installWindowsPath(opts: InstallOptions): InstallOutcome {
  return changeWindowsPath(opts, true)
}
function inspectWindowsPath(opts: InstallOptions): InstallOutcome {
  return changeWindowsPath(opts, false)
}

/** Keep the desktop responsive while PowerShell broadcasts a user PATH update. */
export async function configureUserCli(
  launcher: string,
  env: NodeJS.ProcessEnv,
  write: boolean,
): Promise<InstallOutcome> {
  const platform = process.platform
  if (platform !== 'win32') {
    // Do not create system-wide links for an individual assistant.
    if (env.GENOFFICE_HOME) env = { ...env, HOME: env.GENOFFICE_HOME, XDG_BIN_HOME: undefined }
    const dirs = userBinDirs(env)
    if (!dirs.length) return { status: 'unsupported' }
    const opts = { launcher, env, candidateDirs: dirs }
    if (!write) return inspectCliLink(opts)
    const installed = installCliLink(opts)
    if (installed.status !== 'linked') return installed
    const verified = inspectCliLink(opts)
    return verified.status === 'present' ? installed : verified
  }
  const dir = win32.dirname(launcher)
  // Isolated profiles must never manipulate the interactive user's registry.
  if (env.GENOFFICE_HOME || env.GENOFFICE_E2E === '1' || /[;\0\r\n%]/.test(dir))
    return { status: 'unsupported', location: dir }
  const host = env.SystemRoot ?? env.SYSTEMROOT
  if (!host || !win32.isAbsolute(host)) return { status: 'unsupported', location: dir }
  const exe = win32.join(host, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe')
  return new Promise((resolveResult) => {
    execFile(
      exe,
      ['-NoProfile', '-NonInteractive', '-Command', windowsScript(dir, write)],
      { encoding: 'utf8', windowsHide: true, shell: false, timeout: 15000, maxBuffer: 64 * 1024 },
      (error, stdout) => resolveResult(windowsOutcome(dir, { ok: !error, stdout: stdout || '' })),
    )
  })
}

function runPowerShell(script: string): { ok: boolean; stdout: string } {
  const r = spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', script], {
    encoding: 'utf-8',
    windowsHide: true,
    timeout: 15_000,
  })
  return { ok: r.status === 0, stdout: r.stdout ?? '' }
}

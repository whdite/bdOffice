import { randomUUID } from 'node:crypto'
import {
  existsSync,
  lstatSync,
  mkdirSync,
  readFileSync,
  realpathSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { homedir } from 'node:os'
import { delimiter, dirname, isAbsolute, join, resolve } from 'node:path'

export const cliLauncherName = process.platform === 'win32' ? 'bigdogoffice.cmd' : 'bigdogoffice'

export function skillHome(env: NodeJS.ProcessEnv): string {
  return (
    env.GENOFFICE_HOME || (process.platform === 'win32' ? env.USERPROFILE : env.HOME) || homedir()
  )
}

export function isEphemeralInstall(resourcesPath: string, env: NodeJS.ProcessEnv): boolean {
  if (env.APPIMAGE) return true
  return /^\/Volumes\//.test(resourcesPath) || /\/\.mount_[^/]+\//.test(resourcesPath)
}

export function launcherFilePath(env: NodeJS.ProcessEnv): string {
  return join(env.BIGDOGOFFICE_CLI_DIR || join(skillHome(env), '.bigdogoffice'), 'launcher')
}

function regularFile(path: string) {
  try {
    const st = statSync(path)
    return st.isFile() && st.size > 0
  } catch {
    return false
  }
}

/** Do not execute anything found in PATH or a user-writable discovery record.
 * The actual CLI invocation is the runtime check. */
export function launcherAvailable(dir: string) {
  return (
    !!dir &&
    isAbsolute(dir) &&
    !/[\0\r\n]/.test(dir) &&
    regularFile(join(dir, cliLauncherName)) &&
    (regularFile(join(dir, 'bigdogoffice.cjs')) ||
      regularFile(join(dir, '..', 'dist', 'bigdogoffice.cjs')))
  )
}

function samePath(a: string, b: string) {
  try {
    return realpathSync.native(a) === realpathSync.native(b)
  } catch {
    return resolve(a) === resolve(b)
  }
}

export type LauncherDiscovery = {
  file: string
  state: 'current' | 'missing' | 'stale' | 'other' | 'unsafe'
  recordedDir?: string
  launcher: string
  available: boolean
  onPath: boolean
  /** A different command would win a shell lookup. */
  shadowed?: boolean
  ephemeral: boolean
}

export function inspectLauncherDiscovery(
  dir: string,
  env: NodeJS.ProcessEnv = process.env,
): LauncherDiscovery {
  const file = launcherFilePath(env)
  const launcher = dir ? join(dir, cliLauncherName) : ''
  const available = launcherAvailable(dir)
  const candidates =
    process.platform === 'win32'
      ? [
          'bigdogoffice.ps1',
          'bigdogoffice.com',
          'bigdogoffice.exe',
          'bigdogoffice.bat',
          cliLauncherName,
        ]
      : [cliLauncherName]
  let first: string | undefined
  for (const entry of (env.PATH ?? env.Path ?? '').split(delimiter)) {
    const folder = entry.trim().replace(/^"(.*)"$/, '$1')
    if (!isAbsolute(folder)) continue
    // No shell or executable probes. Never displace a user's command.
    const match = candidates.find((name) => regularFile(join(folder, name)))
    if (match) {
      first = join(folder, match)
      break
    }
  }
  const onPath = !!first && available && samePath(first, launcher)
  const info: LauncherDiscovery = {
    file,
    state: 'missing',
    launcher,
    available,
    onPath,
    ...(first && !onPath && available ? { shadowed: true } : {}),
    ephemeral: isEphemeralInstall(dir, env),
  }
  try {
    const stat = lstatSync(file)
    if (!stat.isFile() || stat.isSymbolicLink() || stat.nlink !== 1 || stat.size > 16384) {
      info.state = 'unsafe'
      return info
    }
    const path = readFileSync(file, 'utf8').trim()
    if (!isAbsolute(path) || /[\0\r\n]/.test(path)) info.state = 'unsafe'
    else {
      info.recordedDir = path
      info.state = !launcherAvailable(path) ? 'stale' : samePath(path, dir) ? 'current' : 'other'
    }
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code !== 'ENOENT') info.state = 'unsafe'
  }
  return info
}

/** Never publish partial data to an already running terminal. Call only for
 * an explicit install/repair. This record does not change the user's PATH. */
export function writeLauncherFile(file: string, launcherDir: string): boolean {
  if (!launcherDir || /[\0\r\n]/.test(launcherDir)) throw new Error('Invalid CLI directory.')
  const content = launcherDir + '\n'
  try {
    const st = lstatSync(file)
    if (!st.isFile() || st.isSymbolicLink() || st.nlink !== 1 || st.size > 16384)
      throw new Error('Unsafe CLI discovery record.')
    if (readFileSync(file, 'utf8') === content) return false
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw e
  }
  const parent = dirname(file)
  mkdirSync(parent, { recursive: true })
  if (lstatSync(parent).isSymbolicLink()) throw new Error('The discovery directory is a link.')
  const tmp = join(parent, '.launcher-' + randomUUID() + '.tmp')
  try {
    writeFileSync(tmp, content, { flag: 'wx', encoding: 'utf8', mode: 0o600 })
    renameSync(tmp, file)
  } finally {
    if (existsSync(tmp)) unlinkSync(tmp)
  }
  return true
}

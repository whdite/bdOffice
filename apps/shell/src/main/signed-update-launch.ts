import { execFile, spawn } from 'node:child_process'
import { existsSync } from 'node:fs'
import { dirname, join, win32 } from 'node:path'
import { promisify } from 'node:util'
import { decodeCommandOutput } from '@genoffice/electron-utils'

const APP_GUID = '3f5d7f63-7594-530f-aed1-e642bab389d9'
const exec = promisify(execFile)
const normalize = (p: string) => win32.normalize(p).replace(/\\+$/, '').toLowerCase()

/** A silent update is allowed only for the exact installed BigDog identity.
 * Unknown/portable directories use the standard interactive installer.
 */
export async function signedInstallerArgs(executablePath: string): Promise<string[]> {
  const folder = dirname(executablePath)
  if (!existsSync(join(folder, 'Uninstall bigdogoffice.exe'))) return ['--force-run']
  const reg = join(process.env.WINDIR ?? 'C:\\Windows', 'System32', 'reg.exe')
  async function value(root: string, key: string, name: string) {
    try {
      const { stdout } = await exec(reg, ['query', root + '\\' + key, '/v', name, '/reg:64'], {
        encoding: 'buffer',
        windowsHide: true,
        timeout: 4_000,
        maxBuffer: 64 * 1024,
      })
      const output = decodeCommandOutput(stdout)
      for (const line of output.split(/\r?\n/)) {
        const match = /^\s*\S.*?\s+REG_SZ\s+(.+?)\s*$/.exec(line)
        if (match) return match[1]!
      }
    } catch {
      /* lack of a receipt forbids silent upgrade */
    }
    return null
  }
  const matches: string[] = []
  for (const [root, scope] of [
    ['HKCU', '/currentuser'],
    ['HKLM', '/allusers'],
  ]) {
    const [location, uninstall] = await Promise.all([
      value(root!, 'Software\\' + APP_GUID, 'InstallLocation'),
      value(
        root!,
        'Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\' + APP_GUID,
        'UninstallString',
      ),
    ])
    const expected = '"' + join(folder, 'Uninstall bigdogoffice.exe') + '" ' + scope
    if (
      location &&
      uninstall &&
      normalize(location) === normalize(folder) &&
      uninstall.toLowerCase() === expected.toLowerCase()
    )
      matches.push(scope!)
  }
  return matches.length === 1 ? ['--updated', '/S', '--force-run', matches[0]!] : ['--force-run']
}

/** Only called with the path owned and reverified by SignedUpdateFlow. */
export async function launchSignedInstaller(file: string, executablePath: string): Promise<void> {
  const args = await signedInstallerArgs(executablePath)
  await new Promise<void>((resolve, reject) => {
    const child = spawn(file, args, { detached: true, stdio: 'ignore', windowsHide: true })
    child.once('error', reject)
    child.once('spawn', () => {
      child.unref()
      resolve()
    })
  })
}

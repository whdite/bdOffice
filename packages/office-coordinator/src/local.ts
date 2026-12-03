import { randomBytes, randomUUID, timingSafeEqual } from 'node:crypto'
import { homedir, tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { link, mkdir, readFile, unlink, writeFile } from 'node:fs/promises'
import { digest } from './protocol'

export type LocalRole = 'gateway' | 'office' | 'panel'
export function coordinatorHome(): string {
  if (process.env.BIGDOG_COORDINATOR_HOME) return resolve(process.env.BIGDOG_COORDINATOR_HOME)
  if (process.env.GENOFFICE_USER_DATA)
    return resolve(process.env.GENOFFICE_USER_DATA, 'office-coordinator')
  const local =
    process.platform === 'win32'
      ? (process.env.LOCALAPPDATA ?? join(homedir(), 'AppData', 'Local'))
      : (process.env.XDG_STATE_HOME ?? join(homedir(), '.local', 'state'))
  return join(local, 'BigDogOffice', 'coordinator')
}
export function localSocket(home: string, service: 'host' | 'office' | 'gateway'): string {
  const name = 'bigdog-' + digest([resolve(home), service]).slice(0, 32)
  return process.platform === 'win32' ? '\\\\.\\pipe\\' + name : join(tmpdir(), name + '.sock')
}
export async function localToken(home: string, role: LocalRole): Promise<string> {
  await mkdir(home, { recursive: true, mode: 0o700 })
  const path = join(home, role + '.key')
  const read = async () => {
    const token = (await readFile(path, 'utf8')).trim()
    if (!/^[a-f0-9]{64}$/.test(token)) throw new Error('invalid_local_pairing')
    return token
  }
  try {
    return await read()
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') throw err
  }
  const tmp = path + '.' + randomUUID()
  await writeFile(tmp, randomBytes(32).toString('hex'), { flag: 'wx', mode: 0o600 })
  try {
    await link(tmp, path)
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err
  } finally {
    await unlink(tmp).catch(() => {})
  }
  return read()
}
export function authentic(header: string | undefined, token: string): boolean {
  const candidate = Buffer.from(header ?? ''),
    expected = Buffer.from('Bearer ' + token)
  return candidate.length === expected.length && timingSafeEqual(candidate, expected)
}

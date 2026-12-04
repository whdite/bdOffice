import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import {
  lstat,
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  realpath,
  rename,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises'
import { join } from 'node:path'
import { Transform } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import { extract } from 'tar'

const required = [
  'dist/cli/main.js',
  'dist/web/index.html',
  'node_modules/@botiverse/oar/package.json',
]

async function isFile(path: string): Promise<boolean> {
  try {
    return (await stat(path)).isFile()
  } catch (error) {
    if (['ENOENT', 'ENOTDIR'].includes((error as NodeJS.ErrnoException).code ?? '')) return false
    throw error
  }
}

async function complete(root: string): Promise<boolean> {
  return (await Promise.all(required.map((file) => isFile(join(root, file))))).every(Boolean)
}

async function slot(root: string, digest: string) {
  // Leave older or damaged trees alone: an already running gateway may still use one.
  for (let generation = 0; ; generation++) {
    const path = join(root, digest.slice(0, 24) + (generation ? '-' + generation : ''))
    const entry = await lstat(path).catch((error: NodeJS.ErrnoException) => {
      if (error.code === 'ENOENT') return undefined
      throw error
    })
    if (!entry) return { path, ready: false }
    if (
      entry.isDirectory() &&
      (await isFile(join(path, '.ready-sha256'))) &&
      (await readFile(join(path, '.ready-sha256'), 'utf8')).trim() === digest &&
      (await complete(path))
    )
      return { path, ready: true }
  }
}

async function removeAbandonedStages(cache: string) {
  for (const entry of await readdir(cache, { withFileTypes: true })) {
    const owner = /^\.unpack-(\d+)-[a-z\d]{6}$/i.exec(entry.name)
    if (!entry.isDirectory() || !owner || Number(owner[1]) === process.pid) continue
    try {
      process.kill(Number(owner[1]), 0)
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ESRCH')
        await rm(join(cache, entry.name), { recursive: true, force: true }).catch(() => {})
    }
  }
}

/** Development and legacy packages have a loose tree. The Windows installer ships one offline archive. */
export async function resolveMingleRuntime(resources: string, home: string): Promise<string> {
  const archive = join(resources, 'mingle-runtime.tgz')
  const checksum = await readFile(archive + '.sha256', 'utf8').catch(
    (error: NodeJS.ErrnoException) => {
      if (error.code === 'ENOENT') return undefined
      throw error
    },
  )
  if (checksum === undefined) {
    const loose = join(resources, 'mingle')
    if ((await isFile(archive)) || !(await isFile(join(loose, required[0]!))))
      throw Error('The managed gateway package is incomplete.')
    return loose
  }
  const digest = checksum.trim()
  if (!/^[a-f0-9]{64}$/.test(digest)) throw Error('Invalid managed gateway package digest.')
  const root = join(home, 'gateway-runtimes')
  await mkdir(root, { recursive: true, mode: 0o700 })
  const cache = await realpath(root)
  let target = await slot(cache, digest)
  if (target.ready) return target.path

  await removeAbandonedStages(cache)
  const staging = await mkdtemp(join(cache, `.unpack-${process.pid}-`))
  let published = false
  try {
    const hash = createHash('sha256')
    await pipeline(
      createReadStream(archive),
      new Transform({
        transform(chunk, _encoding, callback) {
          hash.update(chunk)
          callback(null, chunk)
        },
      }),
      extract({ cwd: staging, strict: true, preservePaths: false }),
    )
    if (hash.digest('hex') !== digest)
      throw Error('Managed gateway package integrity check failed.')
    if (!(await complete(staging))) throw Error('Managed gateway package is incomplete.')
    await writeFile(join(staging, '.ready-sha256'), digest + '\n', { flag: 'wx', mode: 0o600 })
    while (!target.ready) {
      try {
        await rename(staging, target.path)
        published = true
        return target.path
      } catch (error) {
        const next = await slot(cache, digest)
        if (!next.ready && next.path === target.path) throw error
        target = next
      }
    }
    return target.path
  } finally {
    // mkdtemp allocated this specific unpublished directory under the resolved cache.
    if (!published) await rm(staging, { recursive: true, force: true, maxRetries: 3 })
  }
}

import { lstat, stat } from 'node:fs/promises'
import { dirname, resolve } from 'node:path'
import type { BigIntStats } from 'node:fs'

export class OfficeRevisionError extends Error {
  readonly effect = 'not_applied'
  constructor() {
    super('A file changed during this operation. Read it again.')
    this.name = 'OfficeRevisionError'
  }
}

function identity(file: BigIntStats) {
  return [file.dev, file.ino, file.birthtimeNs].join(':')
}
function version(file: BigIntStats) {
  return [identity(file), file.size, file.mtimeNs, file.ctimeNs].join(':')
}

async function revision(path: string, staged: boolean): Promise<string> {
  let entry: BigIntStats
  try {
    entry = await lstat(path, { bigint: true })
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
    if (staged) throw new OfficeRevisionError()
    // A missing destination is itself a state. Changes to other files in the
    // folder must not invalidate it; replacing the parent directory must.
    return 'new:' + identity(await stat(dirname(path), { bigint: true }))
  }
  if (staged && !entry.isFile()) throw new OfficeRevisionError()
  if (entry.isSymbolicLink()) {
    const physical = await stat(path, { bigint: true })
    return 'link:' + version(entry) + '/' + version(physical)
  }
  return 'entry:' + version(entry)
}

/** One operation owns this closure. It holds no open file and cannot serve
 * as durable evidence or grant access to a different path. */
export async function watchFileRevision(
  filename: string,
  staged = false,
): Promise<() => Promise<void>> {
  const path = resolve(filename)
  const before = await revision(path, staged)
  return async () => {
    // If the parent disappears or a link breaks, the previous revision
    // can no longer authorize a save either.
    const current = await revision(path, staged).catch(() => undefined)
    if (current !== before) throw new OfficeRevisionError()
  }
}

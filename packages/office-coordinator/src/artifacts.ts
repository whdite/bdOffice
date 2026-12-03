import { createHash, randomUUID } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { link, mkdir, open, realpath, stat, unlink } from 'node:fs/promises'
import { basename, dirname, join, relative, isAbsolute } from 'node:path'
import { artifactSchema, digest, fileName, sha256, type Artifact } from './protocol'

/** Only callers that resolved the binding through the host may use its namespace. */
export class ArtifactStore {
  constructor(readonly root: string) {}

  async put(
    scope: string,
    name: string,
    chunks: AsyncIterable<Uint8Array>,
    expected?: Pick<Artifact, 'bytes' | 'sha256'>,
  ): Promise<Artifact> {
    fileName.parse(name)
    const dir = join(this.root, digest(scope))
    await mkdir(dir, { recursive: true, mode: 0o700 })
    const temporary = join(dir, '.' + randomUUID())
    const file = await open(temporary, 'wx', 0o600)
    let bytes = 0
    const hash = createHash('sha256')
    try {
      try {
        for await (const chunk of chunks) {
          bytes += chunk.byteLength
          if (expected && bytes > expected.bytes) throw new Error('artifact_length_mismatch')
          hash.update(chunk)
          await file.writeFile(chunk)
        }
        await file.sync()
      } finally {
        await file.close()
      }
      const ref = { name, bytes, sha256: hash.digest('hex') }
      if (expected && (expected.bytes !== bytes || expected.sha256 !== ref.sha256))
        throw new Error('artifact_mismatch')
      const dest = join(dir, ref.sha256)
      try {
        await link(temporary, dest)
      } catch (err) {
        if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err
        await this.verifiedPath(scope, ref)
      }
      return ref
    } finally {
      await unlink(temporary).catch(() => {})
    }
  }

  async freeze(
    scope: string,
    source: string,
    expected?: Pick<Artifact, 'bytes' | 'sha256'>,
    name = basename(source),
  ): Promise<Artifact> {
    return this.put(scope, name, createReadStream(source), expected)
  }

  async savedVersion(scope: string, workdir: string, name: string, hash: string) {
    fileName.parse(name)
    sha256.parse(hash)
    const stored = join(this.root, digest(scope), hash)
    const existing = await stat(stored).catch((error) => {
      if (error.code === 'ENOENT') return undefined
      throw error
    })
    let ref: Artifact
    if (existing) ref = { name, sha256: hash, bytes: existing.size }
    else {
      const [base, full] = await Promise.all([realpath(workdir), realpath(join(workdir, name))])
      if (relative(join(base, name), full) !== '') throw Error('output_scope_mismatch')
      ref = await this.freeze(scope, full, { bytes: (await stat(full)).size, sha256: hash }, name)
    }
    return { ref, path: await this.verifiedPath(scope, ref) }
  }
  async verifiedPath(scope: string, value: Artifact): Promise<string> {
    const ref = artifactSchema.parse(value)
    const dir = join(this.root, digest(scope)),
      file = join(dir, ref.sha256)
    const [root, path] = await Promise.all([realpath(this.root), realpath(file)])
    const rel = relative(root, path)
    if (isAbsolute(rel) || rel.split(/[\\/]/u).join('/') !== digest(scope) + '/' + ref.sha256)
      throw new Error('artifact_scope_mismatch')
    const info = await stat(path)
    if (!info.isFile() || info.size !== ref.bytes) throw new Error('artifact_length_mismatch')
    const hash = createHash('sha256')
    for await (const chunk of createReadStream(path)) hash.update(chunk)
    if (hash.digest('hex') !== ref.sha256) throw new Error('artifact_digest_mismatch')
    return path
  }

  /** Work on a copy, never the immutable source. Publish a fully verified file without overwriting user edits. */
  async materialize(scope: string, ref: Artifact, destination: string): Promise<void> {
    const source = await this.verifiedPath(scope, ref)
    const dir = dirname(destination)
    await mkdir(dir, { recursive: true, mode: 0o700 })
    const temporary = join(dir, '.input-' + randomUUID())
    const out = await open(temporary, 'wx', 0o600)
    try {
      const hash = createHash('sha256')
      try {
        for await (const chunk of createReadStream(source)) {
          hash.update(chunk)
          await out.writeFile(chunk)
        }
        await out.sync()
      } finally {
        await out.close()
      }
      if (hash.digest('hex') !== ref.sha256) throw new Error('artifact_digest_mismatch')
      try {
        await link(temporary, destination)
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
        const existing = createHash('sha256')
        for await (const chunk of createReadStream(destination)) existing.update(chunk)
        if (existing.digest('hex') !== ref.sha256)
          throw new Error('input_revision_changed', { cause: error })
      }
    } finally {
      await unlink(temporary).catch(() => {})
    }
  }
}

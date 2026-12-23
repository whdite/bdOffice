import { createHash } from 'node:crypto'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { convertOfficeImport } from '@genoffice/file-parse'
import { decodeCsvBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import'
import {
  fileCapability,
  fileExtension,
  acceptsMobileAttachment,
} from '@genoffice/file-parse/file-types'
import { checkOfficeFile, BOT_FILE_LIMIT, sha256 } from '../experimental-bot/files'

export interface MobileFile {
  name: string
  digest: string
  data: Buffer
  working?: { name: string; data: Buffer; digest: string }
}
async function verifyFile(file: MobileFile) {
  const { name, data } = file
  const cap = fileCapability(name)
  if (!cap.importAdapter) return checkOfficeFile(name, data)
  if (cap.importAdapter === 'delimited') {
    if (decodeCsvBuffer(data).includes('\0')) throw new Error('UPLOAD_INVALID')
    return
  }
  // Parse a generated temporary path. Never write a user-controlled name before validation.
  const dir = await mkdtemp(join(tmpdir(), 'bigdog-phone-'))
  try {
    const input = join(dir, 'input.' + fileExtension(name))
    await writeFile(input, data, { flag: 'wx', mode: 0o600 })
    const converted = await convertOfficeImport(input)
    const workingName = name.replace(/\.[^.]+$/, '') + '.' + converted.format
    if (converted.bytes.byteLength > BOT_FILE_LIMIT) throw new Error('UPLOAD_LIMIT')
    await checkOfficeFile(workingName, converted.bytes)
    const body = Buffer.from(converted.bytes)
    file.working = { name: workingName, data: body, digest: sha256(body) }
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
}
interface Pending extends MobileFile {
  next: number
  expires: number
  ready: boolean
  checking?: Promise<void>
}
const MAX_CHUNK = 192 * 1024
const TTL = 15 * 60 * 1000

/** The client never supplies a desktop path. Bytes expire in memory until the
 * same device actually submits a task in the same conversation. */
export class MobileInbox {
  private pending = new Map<string, Pending>()
  constructor(private now: () => number = Date.now) {}
  clear() {
    this.pending.clear()
  }
  private prune() {
    for (const [key, file] of this.pending) if (file.expires <= this.now()) this.pending.delete(key)
  }
  async put(scope: string, params: Record<string, unknown>) {
    const { name, digest, offset, base64, bytes } = params
    this.prune()
    if (
      typeof name !== 'string' ||
      !name.trim() ||
      name.length > 145 ||
      /[\\/:*?"<>|\p{Cc}]/u.test(name) ||
      /[. ]$/.test(name) ||
      !acceptsMobileAttachment(name)
    )
      throw new Error('UPLOAD_UNSUPPORTED')
    if (
      typeof bytes !== 'number' ||
      !Number.isSafeInteger(bytes) ||
      bytes < 1 ||
      bytes > BOT_FILE_LIMIT
    )
      throw new Error('UPLOAD_LIMIT')
    if (
      typeof digest !== 'string' ||
      !/^[0-9a-f]{64}$/.test(digest) ||
      typeof offset !== 'number' ||
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      typeof base64 !== 'string' ||
      !base64.length ||
      base64.length > (MAX_CHUNK * 4) / 3
    )
      throw new Error('UPLOAD_INVALID')
    const chunk = Buffer.from(base64, 'base64')
    if (!chunk.length || chunk.toString('base64') !== base64 || offset + chunk.length > bytes)
      throw new Error('UPLOAD_INVALID')
    const id = createHash('sha256')
      .update(JSON.stringify([name, digest, bytes]))
      .digest('hex')
    const key = scope + ':' + id
    let file = this.pending.get(key)
    if (!file) {
      if (offset !== 0) throw new Error('UPLOAD_MISSING')
      if (
        this.pending.size >= 32 ||
        [...this.pending.values()].reduce(
          (n, f) => n + f.data.length + (f.working?.data.length ?? 0),
          bytes,
        ) >
          64 * 1024 * 1024
      )
        throw new Error('UPLOAD_LIMIT')
      file = {
        name,
        digest,
        data: Buffer.alloc(bytes),
        next: 0,
        expires: this.now() + TTL,
        ready: false,
      }
      this.pending.set(key, file)
    }
    if (offset === file.next) {
      chunk.copy(file.data, offset)
      file.next += chunk.length
    } else if (
      offset + chunk.length > file.next ||
      !file.data.subarray(offset, offset + chunk.length).equals(chunk)
    )
      throw new Error('UPLOAD_INVALID')
    file.expires = this.now() + TTL
    if (file.next === bytes && !file.ready) {
      try {
        if (sha256(file.data) !== digest) throw new Error()
        file.checking ??= verifyFile(file)
        await file.checking
        if (this.pending.get(key) !== file) throw new Error('UPLOAD_MISSING')
        if (
          [...this.pending.values()].reduce(
            (size, entry) => size + entry.data.length + (entry.working?.data.length ?? 0),
            0,
          ) >
          64 * 1024 * 1024
        )
          throw new Error('UPLOAD_LIMIT')
        file.ready = true
      } catch (error) {
        if (this.pending.get(key) === file) this.pending.delete(key)
        if (error instanceof Error && ['UPLOAD_MISSING', 'UPLOAD_LIMIT'].includes(error.message))
          throw error
        throw new Error('UPLOAD_INVALID')
      }
    }
    return { id, nextOffset: file.next, ready: file.ready }
  }
  files(scope: string, ids: string[]): MobileFile[] {
    this.prune()
    if (!Array.isArray(ids) || ids.length > 4 || ids.length !== new Set(ids).size)
      throw new Error('UPLOAD_LIMIT')
    let total = 0
    return ids.map((id) => {
      const file = this.pending.get(scope + ':' + id)
      if (!file?.ready) throw new Error('UPLOAD_MISSING')
      total += file.data.length
      if (total > 24 * 1024 * 1024) throw new Error('UPLOAD_LIMIT')
      return {
        name: file.name,
        data: file.data,
        digest: file.digest,
        ...(file.working ? { working: file.working } : {}),
      }
    })
  }
  release(scope: string, ids: string[]) {
    for (const id of ids) this.pending.delete(scope + ':' + id)
  }
}

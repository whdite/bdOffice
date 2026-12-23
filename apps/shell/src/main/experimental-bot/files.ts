import { createHash, randomUUID } from 'node:crypto'
import { link, mkdir, lstat, realpath, readFile, writeFile, unlink } from 'node:fs/promises'
import { basename, join } from 'node:path'
import JSZip from 'jszip'
import { copyFileExclusive } from '@genoffice/electron-utils/copy-file'
import { assertZipInflatesWithinLimits } from '@genoffice/zip-gate'
import { fileCapability } from '@genoffice/file-parse/file-types'
import { inspectImageFile } from '@genoffice/file-parse/image-file'
export const BOT_FILE_LIMIT = 16 * 1024 * 1024
export const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const officeParts = {
  docx: 'word/document.xml',
  xlsx: 'xl/workbook.xml',
  xlsm: 'xl/workbook.xml',
  pptx: 'ppt/presentation.xml',
}
export async function checkOfficeFile(name: string, bytes: Uint8Array): Promise<void> {
  const cap = fileCapability(name),
    type = cap.kind
  if (!cap.botAttachment || bytes.length > BOT_FILE_LIMIT) throw new Error('invalid_office_file')
  try {
    if (type === 'docx' || type === 'xlsx' || type === 'xlsm' || type === 'pptx') {
      await assertZipInflatesWithinLimits(bytes)
      const zip = await JSZip.loadAsync(bytes)
      if (!zip.file('[Content_Types].xml') || !zip.file(officeParts[type])) throw new Error()
    } else if (cap.parser === 'plain') {
      const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
      if (text.includes('\0')) throw new Error()
      if (type === 'json') JSON.parse(text)
    } else if (cap.read === 'image') {
      if (!inspectImageFile(name, bytes)) throw new Error()
    } else if (type === 'pdf') {
      const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
      if (!(
        data.subarray(0, 5).equals(Buffer.from('%PDF-')) && data.subarray(-1024).includes('%%EOF')
      ))
        throw new Error()
    } else throw new Error()
  } catch {
    throw new Error('invalid_office_file')
  }
}
/** Write only a verified work copy into this task's directory. Retrying a handoff
 * checks an existing file instead of overwriting a user's later edits. */
export async function stageOfficeFile(
  root: string,
  session: string,
  index: number,
  name: string,
  hash: string,
  bytes: Uint8Array,
  folder: 'BigDog Bot' | 'Mobile Files' = 'BigDog Bot',
): Promise<string> {
  if (!/^[a-z0-9_-]+$/iu.test(session) || sha256(bytes) !== hash)
    throw new Error('bot_file_changed')
  let parent = await realpath(root)
  for (const segment of [folder, session]) {
    const child = join(parent, segment)
    try {
      await mkdir(child, { mode: 0o700 })
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== 'EEXIST') throw e
    }
    if ((await lstat(child)).isSymbolicLink() || (await realpath(child)) !== child)
      throw new Error('bot_unsafe_work_directory')
    parent = child
  }
  const safe = basename(name.replaceAll('\\', '/'))
    .replace(/[<>:"/\\|?*\p{Cc}]/gu, '_')
    .slice(-150)
  const destination = join(parent, `${index + 1}-${safe}`)
  const tmp = join(parent, '~' + randomUUID() + '.tmp')
  await writeFile(tmp, bytes, { flag: 'wx', mode: 0o600, flush: true })
  try {
    try {
      try {
        await link(tmp, destination)
      } catch (error) {
        if (
          !['ENOSYS', 'ENOTSUP', 'EOPNOTSUPP', 'EPERM', 'EXDEV'].includes(
            (error as NodeJS.ErrnoException).code ?? '',
          )
        )
          throw error
        await copyFileExclusive(tmp, destination)
      }
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== 'EEXIST') throw e
      const stat = await lstat(destination)
      if (
        !stat.isFile() ||
        stat.isSymbolicLink() ||
        stat.size !== bytes.length ||
        sha256(await readFile(destination)) !== hash
      )
        throw new Error('bot_work_copy_changed', { cause: e })
    }
  } finally {
    await unlink(tmp)
  }
  return destination
}

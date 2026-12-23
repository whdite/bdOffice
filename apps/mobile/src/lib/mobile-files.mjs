import { sha256 } from '@noble/hashes/sha2.js'
import { fileCapability, acceptsMobileAttachment } from '@genoffice/file-parse/file-types'

export const MAX_FILE = 16 * 1024 * 1024
export const MAX_BATCH = 24 * 1024 * 1024
export const fileGroups = [
  ['all', '全部'],
  ['office', '文档'],
  ['table', '表格'],
  ['slides', '演示'],
  ['image', '图片'],
  ['text', '文本'],
  ['other', '其他'],
]
export function fileGroup(name) {
  const cap = fileCapability(name)
  if (cap.preview === 'image') return 'image'
  if (cap.family === 'sheet') return 'table'
  if (cap.family === 'slides') return 'slides'
  if (cap.parser === 'plain') return 'text'
  return cap.mobileDocument || cap.mobilePdfPreview ? 'office' : 'other'
}
export function fileSize(n) {
  if (n < 1024) return n + ' B'
  if (n < 1048576) return +(n / 1024).toFixed(1) + ' KB'
  return +(n / 1048576).toFixed(1) + ' MB'
}
export function visibleFiles(list, group, query) {
  const term = query.trim().toLocaleLowerCase()
  return list.filter(
    (file) =>
      (group === 'all' || fileGroup(file.name) === group) &&
      file.name.toLocaleLowerCase().includes(term),
  )
}
export function textContent(bytes) {
  if (bytes[0] === 255 && bytes[1] === 254) return new TextDecoder('utf-16le').decode(bytes)
  if (bytes[0] === 254 && bytes[1] === 255) return new TextDecoder('utf-16be').decode(bytes)
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    return new TextDecoder('gb18030').decode(bytes)
  }
}
// Read only a bounded preview. Quoted separators and newlines belong to the cell.
export function tablePreview(text, delimiter = ',') {
  const rows = []
  let row = [],
    cell = '',
    quoted = false,
    clipped = false,
    width = 0
  const add = () => {
    if (row.length < 40) row.push(cell)
    else clipped = true
    cell = ''
  }
  const finish = () => {
    add()
    width = Math.max(width, row.length)
    rows.push(row)
    row = []
  }
  const limit = Math.min(text.length, 512 * 1024)
  let i = 0
  for (; i < limit && rows.length < 200; i++) {
    const c = text[i]
    if (c === '"' && (quoted || !cell)) {
      if (quoted && text[i + 1] === '"') {
        i++
        if (cell.length < 256) cell += '"'
        else clipped = true
      } else quoted = !quoted
    } else if (!quoted && c === delimiter) add()
    else if (!quoted && (c === '\n' || c === '\r')) {
      if (c === '\r' && text[i + 1] === '\n') i++
      finish()
    } else if (cell.length < 256) cell += c
    else clipped = true
  }
  if (rows.length < 200 && (cell || row.length || text[i - 1] === '"')) finish()
  return { rows, width, clipped: clipped || i < text.length }
}
export function toBase64(bytes) {
  const parts = []
  for (let i = 0; i < bytes.length; i += 24576)
    parts.push(btoa(String.fromCharCode(...bytes.subarray(i, i + 24576))))
  return parts.join('')
}
export function checkSelection(files) {
  if (
    files.length > 4 ||
    files.some((f) => f.size < 1 || f.size > MAX_FILE) ||
    files.reduce((sum, f) => sum + f.size, 0) > MAX_BATCH
  )
    throw new Error('UPLOAD_LIMIT')
  if (
    files.some(
      (f) =>
        !acceptsMobileAttachment(f.name) ||
        f.name.length > 145 ||
        /[\\/:*?"<>|\x00-\x1f]/.test(f.name),
    )
  )
    throw new Error('UPLOAD_UNSUPPORTED')
}
export async function sendFiles(files, session, client, onProgress, current) {
  checkSelection(files)
  const ids = []
  const total = files.reduce((sum, f) => sum + f.size, 0)
  let sent = 0
  for (const file of files) {
    // Hash in bounded windows, then transmit slices. Offset zero doubles as a
    // probe: the host validates the repeated bytes and returns its durable position.
    const chunkSize = 192 * 1024
    const hash = sha256.create()
    const readSlice = async (offset) => {
      if (!current()) throw new Error('STALE_CONNECTION')
      const chunk = new Uint8Array(await file.slice(offset, offset + chunkSize).arrayBuffer())
      if (chunk.length !== Math.min(chunkSize, file.size - offset))
        throw new Error('UPLOAD_INVALID')
      if (!current()) throw new Error('STALE_CONNECTION')
      return chunk
    }
    if (!file.size) throw new Error('UPLOAD_INVALID')
    for (let start = 0; start < file.size; start += chunkSize) hash.update(await readSlice(start))
    const digest = Array.from(hash.digest(), (b) => b.toString(16).padStart(2, '0')).join('')
    let offset = 0
    while (offset < file.size) {
      const chunk = await readSlice(offset)
      const data = {
        sessionId: session,
        name: file.name,
        digest,
        bytes: file.size,
        offset,
        base64: toBase64(chunk),
      }
      let result
      try {
        result = await client.rpc('attachments.put', data)
      } catch (e) {
        if (e.code !== 'NETWORK_ERROR' || !current()) throw e
        result = await client.rpc('attachments.put', data)
      }
      if (!current()) throw new Error('STALE_CONNECTION')
      if (
        !Number.isSafeInteger(result?.nextOffset) ||
        result.nextOffset < offset + chunk.length ||
        result.nextOffset > file.size
      )
        throw new Error('UPLOAD_INVALID')
      offset = result.nextOffset
      onProgress(Math.floor(((sent + offset) * 100) / total))
      if (offset === file.size) {
        if (!result.ready || !/^[0-9a-f]{64}$/.test(result.id)) throw new Error('UPLOAD_INVALID')
        if (!ids.includes(result.id)) ids.push(result.id)
      }
    }
    sent += file.size
  }
  return ids
}
export function nativeDownloadSink(bridge, scope, file) {
  if (!bridge?.startDownload || !bridge?.appendDownload || !bridge?.finishDownload) return null
  return {
    start: () => bridge.startDownload(scope, file.digest, file.bytes),
    append: (offset, encoded) => bridge.appendDownload(offset, encoded),
    cancel: () => bridge.cancelDownload(),
    finish: () =>
      new Promise((resolve, reject) => {
        globalThis.__bigdogSaveDone = (state) => {
          delete globalThis.__bigdogSaveDone
          if (state === 'failed') reject(new Error('SAVE_FAILED'))
          else resolve(state === 'saved')
        }
        try {
          bridge.finishDownload(file.name)
        } catch {
          delete globalThis.__bigdogSaveDone
          reject(new Error('SAVE_FAILED'))
        }
      }),
  }
}
export async function downloadFile(file, bytes) {
  if (globalThis.BigDogNative?.saveFile) {
    return new Promise((resolve, reject) => {
      globalThis.__bigdogSaveDone = (state) => {
        delete globalThis.__bigdogSaveDone
        if (state === 'failed') reject(new Error('SAVE_FAILED'))
        else resolve(state === 'saved')
      }
      try {
        globalThis.BigDogNative.saveFile(file.name, toBase64(bytes))
      } catch {
        delete globalThis.__bigdogSaveDone
        reject(new Error('SAVE_FAILED'))
      }
    })
  }
  if (globalThis.BigDogNative) throw new Error('SAVE_FAILED')
  const a = document.createElement('a')
  const url = URL.createObjectURL(new Blob([bytes], { type: 'application/octet-stream' }))
  a.href = url
  a.download = file.name
  document.body.appendChild(a)
  a.click()
  a.remove()
  setTimeout(() => URL.revokeObjectURL(url), 60000)
  return true
}

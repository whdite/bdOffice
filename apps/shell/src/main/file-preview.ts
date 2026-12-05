import { BrowserWindow, ipcMain, shell } from 'electron'
import { join } from 'node:path'
import { existsSync, realpathSync, statSync } from 'node:fs'
import { FILE_PREVIEW_CHANNELS as CH, type PreviewFileEntry } from '../shared/file-preview-api'
import { buildPreviewGallery, readPreviewEntry } from './file-preview-gallery'
import type { LocalImageDecoder } from './local-file-reader'

type Viewer = {
  win: BrowserWindow
  selected: string
  zh: boolean
  neighbors: boolean
  entries?: PreviewFileEntry[]
  generation: number
  omitted?: boolean
}
type DecodeInput = Parameters<LocalImageDecoder>[0]
type DecodeResult = Awaited<ReturnType<LocalImageDecoder>>
type DecodeJob = { input: DecodeInput; settle(result: DecodeResult | Error): void }
let viewer: Viewer | undefined
let registered = false
const decoders = new Map<number, DecodeJob>()
function viewerFor(id: number) {
  if (!viewer || viewer.win.isDestroyed() || viewer.win.webContents.id !== id)
    throw new Error('Invalid file preview session.')
  return viewer
}
function entryAt(session: Viewer, index: unknown) {
  if (typeof index !== 'number' || !Number.isInteger(index) || !session.entries?.[index])
    throw new Error('Invalid preview file index.')
  return session.entries[index]!
}
function register() {
  if (registered) return
  registered = true
  ipcMain.handle(CH.init, async (event) => {
    const session = viewerFor(event.sender.id),
      generation = session.generation
    const gallery = await buildPreviewGallery(session.selected, 1000, session.neighbors)
    if (session.generation !== generation) throw new Error('Preview changed.')
    session.entries = gallery.entries
    session.omitted = gallery.omitted
    return { ...gallery, zh: session.zh }
  })
  ipcMain.handle(CH.load, async (event, index: unknown) => {
    const session = viewerFor(event.sender.id),
      generation = session.generation
    const entry = entryAt(session, index)
    const result = await readPreviewEntry(entry)
    if (session.generation !== generation) throw new Error('Preview changed.')
    session.win.setTitle(`${entry.name} — ${session.zh ? '文件预览' : 'File preview'}`)
    return result
  })
  ipcMain.handle(CH.reveal, (event, index: unknown) => {
    const entry = entryAt(viewerFor(event.sender.id), index)
    shell.showItemInFolder(entry.path)
  })
  ipcMain.handle(CH.decodeInput, (event) => decoders.get(event.sender.id)?.input ?? null)
  ipcMain.handle(CH.decodeResult, (event, raw: unknown) => {
    const job = decoders.get(event.sender.id)
    if (!job) return
    const result = raw as Partial<DecodeResult> & { error?: unknown }
    if (
      typeof result?.base64 !== 'string' ||
      result.base64.length > 17 * 1024 * 1024 ||
      typeof result.width !== 'number' ||
      typeof result.height !== 'number'
    )
      job.settle(
        new Error(typeof result?.error === 'string' ? result.error : 'Image conversion failed.'),
      )
    else job.settle({ base64: result.base64, width: result.width, height: result.height })
  })
}
function makeWindow(decoder = false, parent?: BrowserWindow) {
  const win = new BrowserWindow({
    width: decoder ? 16 : 1080,
    height: decoder ? 16 : 760,
    minWidth: decoder ? undefined : 620,
    minHeight: decoder ? undefined : 420,
    show: false,
    backgroundColor: '#161c25',
    ...(parent && !parent.isDestroyed() ? { parent } : {}),
    webPreferences: {
      preload: join(__dirname, '../preload/file-preview.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      webSecurity: true,
      backgroundThrottling: false,
    },
  })
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  win.webContents.on('will-navigate', (e) => e.preventDefault())
  win.webContents.on('will-redirect', (e) => e.preventDefault())
  win.setMenuBarVisibility(false)
  return win
}
function load(win: BrowserWindow, decoder = false) {
  return process.env.ELECTRON_RENDERER_URL
    ? win.loadURL(
        `${process.env.ELECTRON_RENDERER_URL}/file-preview.html${decoder ? '?decode=1' : ''}`,
      )
    : win.loadFile(
        join(__dirname, '../renderer/file-preview.html'),
        decoder ? { query: { decode: '1' } } : undefined,
      )
}

/** Only open a host-authorized file. A non-openable file gets an information
 * preview, never a platform shell launch. Reuse the viewer for a new gallery. */
export function openFilePreview(
  path: string,
  zh: boolean,
  parent?: BrowserWindow,
  neighbors = true,
): boolean {
  try {
    if (!existsSync(path) || !statSync(path).isFile()) return false
    const selected = realpathSync.native(path)
    register()
    if (viewer && !viewer.win.isDestroyed()) {
      viewer.selected = selected
      viewer.entries = undefined
      viewer.zh = zh
      viewer.neighbors = neighbors
      viewer.generation++
      viewer.win.webContents.reload()
      viewer.win.show()
      viewer.win.focus()
      return true
    }
    const win = makeWindow(false, parent)
    const session: Viewer = { win, selected, zh, neighbors, generation: 0 }
    viewer = session
    win.setTitle(zh ? '文件预览' : 'File preview')
    win.once('ready-to-show', () => win.show())
    win.on('closed', () => {
      if (viewer === session) viewer = undefined
    })
    void load(win).catch(() => {
      if (!win.isDestroyed()) win.close()
    })
    return true
  } catch {
    return false
  }
}
let decodeQueue: Promise<unknown> = Promise.resolve()
function decodeOne(input: DecodeInput): Promise<DecodeResult> {
  return new Promise((resolve, reject) => {
    register()
    const win = makeWindow(true),
      id = win.webContents.id
    let finished = false
    const timer = setTimeout(() => finish(new Error('Local image conversion timed out.')), 20000)
    function finish(result: DecodeResult | Error) {
      if (finished) return
      finished = true
      clearTimeout(timer)
      decoders.delete(id)
      if (!win.isDestroyed()) win.destroy()
      if (result instanceof Error) reject(result)
      else resolve(result)
    }
    decoders.set(id, { input, settle: finish })
    win.on('closed', () => finish(new Error('Image converter closed.')))
    void load(win, true).catch((e) => finish(e instanceof Error ? e : new Error(String(e))))
  })
}
/** Rasterize in an isolated Chromium image decoder, with no FS API or host
 * navigation. Only stored job bytes enter; the result is validated again. */
export const decodeLocalImage: LocalImageDecoder = (input) => {
  const task = decodeQueue.then(() => decodeOne(input))
  decodeQueue = task.catch(() => {})
  return task
}

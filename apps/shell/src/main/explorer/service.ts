import { app, dialog, ipcMain, shell, type WebContents } from 'electron'
import { randomUUID, createHash } from 'node:crypto'
import { basename, join } from 'node:path'
import { createReadStream } from 'node:fs'
import {
  EXPLORER_CHANNELS as channels,
  actionsFor,
  type ExplorerNoticeAction,
  type ExplorerNotice,
  type ExplorerState,
} from '../../shared/explorer'
import { assertTrustedSettingsSender } from '../trusted-settings-sender'
import { applyExplorerRegistry, configSchema, preferences, savePreferences } from './registry'
import {
  checkedPath,
  dispatchSelection,
  SelectionQueue,
  type JobHost,
  type NoticeUpdate,
  type Selection,
} from './commands'
import { ExplorerPopupWindow } from './popup'
import type { AssistantTaskService } from '../agent-tasks/service'
import { observeExplorerTask } from './tasks'

interface Options {
  path: () => string
  zh: () => boolean
  contents: () => WebContents | undefined
  workflow: () => JobHost['workflow']
  submit: JobHost['submit']
  tasks: () => AssistantTaskService
  resume: (session: string) => Promise<void>
  open: (file: string) => boolean
  upload?: JobHost['upload']
}
interface Result {
  title: string
  zh: boolean
  update: NoticeUpdate
  controller?: AbortController
  off?: () => void
  timer?: NodeJS.Timeout
  hidden?: boolean
  terminal?: boolean
}
const message = (error: unknown) =>
  String(error instanceof Error ? error.message : error).slice(0, 350)

export class ExplorerService {
  private rows = new Map<string, Result>()
  private popup: ExplorerPopupWindow
  private saving = false
  private queue = new SelectionQueue((input) => this.run(input))
  private started = false
  private backlog: (Selection | null)[] = []
  private closed = false
  private active = 0
  private installed =
    app.isPackaged &&
    process.platform === 'win32' &&
    basename(process.execPath).toLowerCase() === 'bigdogoffice.exe' &&
    process.env.GENOFFICE_E2E !== '1'
  constructor(private o: Options) {
    this.popup = new ExplorerPopupWindow((...args) => void this.act(...args))
    ipcMain.handle(channels.settings, (event) => {
      assertTrustedSettingsSender(event, o.contents())
      return this.state()
    })
    ipcMain.handle(channels.folder, async (event) => {
      assertTrustedSettingsSender(event, o.contents())
      const pick = await dialog.showOpenDialog({ properties: ['openDirectory', 'createDirectory'] })
      return pick.canceled ? null : (pick.filePaths[0] ?? null)
    })
    ipcMain.handle(channels.save, async (event, raw) => {
      assertTrustedSettingsSender(event, o.contents())
      if (this.saving) throw Error('正在应用菜单，请稍候。')
      this.saving = true
      try {
        const parsed = configSchema.safeParse(raw)
        if (!parsed.success) throw Error('请检查任务名称、指令和重复项。')
        const next = parsed.data
        if (next.enabled) {
          if (!actionsFor(next, !!o.upload).length) throw Error('请至少选择一个菜单项。')
          if (next.actions.includes('split') && !next.column) throw Error('请填写拆分使用的列名。')
          if (next.destination === 'folder') await checkedPath(o.workflow(), next.folder, true)
        }
        await savePreferences(o.path(), next, async (settings) => {
          if (this.installed)
            await applyExplorerRegistry(settings, process.execPath, !!o.upload, o.zh())
        })
        return this.state()
      } catch (e) {
        return this.state(message(e))
      } finally {
        this.saving = false
      }
    })
  }
  private state(error?: string): ExplorerState {
    return {
      settings: preferences(this.o.path()),
      installed: this.installed,
      cloud: !!this.o.upload,
      error,
    }
  }
  get busy() {
    return (
      this.queue.busy ||
      this.active > 0 ||
      this.saving ||
      this.backlog.length > 0 ||
      [...this.rows.values()].some(
        (r) => !r.terminal && (r.update.state === 'working' || !!r.update.task),
      )
    )
  }
  start() {
    this.started = true
    for (const item of this.backlog.splice(0)) this.accept(item)
  }
  accept(item: Selection | null) {
    if (this.closed) return
    if (!this.started) {
      this.backlog.push(item)
      return
    }
    if (!item) {
      this.rows.set(randomUUID(), {
        zh: this.o.zh(),
        title: '大狗 Office',
        terminal: true,
        update: { state: 'error', text: '无法识别所选文件，请重新选择本地文件。' },
      })
      this.draw()
      return
    }
    this.queue.add(item)
  }
  private async run(input: Selection) {
    if (this.closed) return
    const id = randomUUID()
    const o = this.o
    const cfg = preferences(o.path())
    const action = actionsFor(cfg, !!o.upload).find((a) => a.id === input.action)
    const zh = o.zh()
    const controller = new AbortController()
    const row: Result = {
      zh,
      title: action ? (zh ? action.zh : action.en) : '大狗 Office',
      controller,
      update: { state: 'working', text: zh ? '正在准备…' : 'Preparing…' },
    }
    this.rows.set(id, row)
    this.active++
    this.draw()
    try {
      const h = o.workflow()
      const result = await dispatchSelection(
        input,
        cfg,
        {
          zh,
          templates: app.isPackaged
            ? join(process.resourcesPath, 'shell-new')
            : join(app.getAppPath(), 'build/shell-new'),
          directory: h.defaultFolder(),
          workflow: { ...h, progress: (text) => this.set(id, { state: 'working', text }, false) },
          submit: o.submit,
          upload: o.upload,
          chooseReference: async () => {
            const picked = await dialog.showOpenDialog({
              title: zh ? '选择 Word 范文' : 'Choose a Word reference',
              properties: ['openFile'],
              filters: [{ name: 'Word', extensions: ['docx', 'doc', 'wps', 'odt', 'dotx'] }],
            })
            return picked.canceled ? undefined : picked.filePaths[0]
          },
        },
        controller.signal,
      )
      if (this.closed) return
      row.controller = undefined
      if (result.task) {
        row.off = observeExplorerTask(o.tasks().store, result.task, zh, (u, end) =>
          this.set(id, u, end),
        )
      } else this.set(id, result, true)
    } catch (e) {
      const text = controller.signal.aborted ? (zh ? '操作已取消。' : 'Cancelled.') : message(e)
      this.set(id, { state: 'error', text }, true)
    } finally {
      this.active--
    }
  }
  private set(id: string, update: NoticeUpdate, terminal: boolean) {
    const row = this.rows.get(id)
    if (!row || this.closed) return
    if (terminal || row.update.state !== update.state) row.hidden = false
    row.terminal = terminal
    row.update = update
    clearTimeout(row.timer)
    if (terminal) row.timer = setTimeout(() => this.dismiss(id), 45000)
    this.draw()
  }
  private draw() {
    if (this.closed) return
    const rows: ExplorerNotice[] = []
    for (const [id, row] of this.rows) {
      if (row.hidden) continue
      const { state, text, files, task } = row.update
      rows.unshift({
        id,
        title: row.title,
        text,
        state,
        files: files?.map((f) => basename(f.path)) ?? [],
        session: !!task,
        cancel: !!row.controller && !row.terminal,
        zh: row.zh,
      })
    }
    this.popup.update(rows)
  }
  private dismiss(id: string) {
    const row = this.rows.get(id)
    if (!row) return
    if (row.terminal) {
      clearTimeout(row.timer)
      row.off?.()
      this.rows.delete(id)
    } else row.hidden = true
    this.draw()
  }
  private async act(id: string, action: ExplorerNoticeAction, index: number) {
    const row = this.rows.get(id)
    if (!row) return
    if (action === 'close') return this.dismiss(id)
    if (action === 'cancel') {
      row.controller?.abort()
      return
    }
    try {
      const { task, files } = row.update
      if (task) this.o.tasks().store.assertVisible(task)
      if (action === 'session' && task) {
        await this.o.resume(this.o.tasks().store.get(task).sessionId)
      } else if (action === 'open' || action === 'reveal') {
        const file = files?.[index]
        if (!file) return
        const p = await checkedPath(this.o.workflow(), file.path, false)
        const hash = createHash('sha256')
        for await (const chunk of createReadStream(p)) hash.update(chunk)
        if (hash.digest('hex') !== file.digest) throw Error('文件版本已变更，请在输出目录中核对。')
        if (action === 'reveal') shell.showItemInFolder(p)
        else if (!this.o.open(p)) throw Error('无法打开此文件，请在目录中查看。')
      }
    } catch (e) {
      this.set(id, { ...row.update, state: 'error', text: message(e) }, !!row.terminal)
    }
  }
  close() {
    this.closed = true
    this.queue.close()
    for (const row of this.rows.values()) {
      clearTimeout(row.timer)
      row.off?.()
      if (!row.terminal) row.controller?.abort()
    }
    this.rows.clear()
    this.popup.close()
  }
}

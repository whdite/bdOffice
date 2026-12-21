import { join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { pathToFileURL } from 'node:url'
import {
  BrowserWindow,
  Menu,
  app,
  clipboard,
  webContents,
  dialog,
  ipcMain,
  nativeTheme,
  screen,
  type IpcMainEvent,
  type IpcMainInvokeEvent,
  type WebContents,
} from 'electron'
import {
  DEFAULT_PET_PREFERENCES,
  PET_CHANNELS as CH,
  type PetLayout,
  type PetPreferences,
  type PetSnapshot,
} from '../../shared/desktop-pet-api'
import type { AssistantTaskStore } from '../agent-tasks/assistant-store'
import { PET_SETTINGS_CHANNELS as SETTINGS } from '../../shared/desktop-pet-settings'
import { readAppSettings, writeAppSetting } from '../app-settings'
import { readAssistantProfile, saveAssistantProfile } from '../assistant-memory'
import { checkPetStartup } from './startup'
import type { AssistantProfile } from '../../shared/assistant-memory'
import { assertTrustedSettingsSender } from '../trusted-settings-sender'
import { parsePetCommand, petBoardCommand, petDroppedPaths, petSettingsChange } from './contract'
import { readPetBoard, type PetBot } from './todos'
import { PetConversationHost, type PetServices } from './conversation'
import { PetAlerts } from './alerts'
import { PetSuggestions, needsFollowUp, type PetDeadline } from './suggestions'
import { documentMaterial, textMaterial } from './material'
import { dictateLocally } from './voice'
import type { DocumentContextSource, DocumentContextService } from '../document-context/service'
import { petPreferences, placePet, storedPoint, type Point } from './geometry'

interface DesktopPetOptions extends PetServices {
  modelConfigured(): Promise<boolean>
  document(): DocumentContextSource | null
  contexts(): DocumentContextService
  upcoming(workspace: string, now: number): PetDeadline | undefined
  settingsPath(): string
  shell(): WebContents | undefined
  store(): AssistantTaskStore
  botEnabled(): boolean
  bot(): PetBot
  onSessionsChanged(handler: () => void): () => void
  openBot(botId?: string): Promise<void>
  openTask(taskId: string): Promise<void>
  openSettings(section: 'experiments' | 'aiModel'): void
  syncTray(): void
}

export class DesktopPetHost {
  private win?: BrowserWindow
  private entry = ''
  private preferences = { ...DEFAULT_PET_PREFERENCES }
  private anchor?: Point
  private layout?: PetLayout
  private expanded = false
  private panelHeight = 154
  private ignoreMouse = false
  private dragOffset?: Point
  private lastBounds?: Electron.Rectangle
  private serial = 0
  private hasBot = false
  private timer?: ReturnType<typeof setTimeout>
  private unwatch?: () => void
  private unwatchSessions?: () => void
  private readonly alerts = new PetAlerts()
  private readonly suggestions = new PetSuggestions()
  private hintTimer?: ReturnType<typeof setInterval>
  private hintEpoch = 0
  private lastRecent = 0
  private recent?: import('../../shared/assistant-task-api').AssistantTaskView
  private boardFocus?: string
  private recording?: AbortController
  private intakeError?: string
  private readonly keyHandlers = new Map<WebContents, () => void>()
  private domain?: string
  private profile?: AssistantProfile
  private guide?: { id: string; checkedWorkspace?: string; finished?: boolean }
  private readonly conversation: PetConversationHost

  constructor(private readonly options: DesktopPetOptions) {
    this.conversation = new PetConversationHost(options, () => this.schedule())
    const guard = (event: IpcMainInvokeEvent) => assertTrustedSettingsSender(event, options.shell())
    ipcMain.handle(SETTINGS.profile, (event) => {
      guard(event)
      return readAssistantProfile(options.settingsPath(), options.domain())
    })
    ipcMain.handle(SETTINGS.saveProfile, (event, value: unknown) => {
      guard(event)
      return this.saveProfile(value, false)
    })
    ipcMain.handle(SETTINGS.startGuide, (event) => {
      guard(event)
      if (!this.win || !this.enabled) throw new Error('pet_unavailable')
      this.cancelSpeech()
      this.guide = { id: randomUUID() }
      this.expand(true)
      this.publish()
    })
    ipcMain.handle(CH.checkGuide, async (event, id: unknown) => {
      const guide = this.requireGuide(event, id)
      if (guide.finished) throw new Error('pet_context_changed')
      guide.checkedWorkspace = undefined
      const checks = await checkPetStartup({
        connectWorkspace: async () => {
          await this.conversation.connect()
          return !!this.conversation.workspaceIdentity && !this.conversation.isUnavailable
        },
        readTaskHistory: () => {
          // A new assistant has no session. Probe the same read path without creating one.
          this.options.store().currentForSession(this.conversation.boundSession ?? guide.id)
        },
        modelConfigured: () => this.options.modelConfigured(),
      })
      this.requireGuide(event, id)
      if (checks.workspace && checks.tasks)
        guide.checkedWorkspace = this.conversation.workspaceIdentity
      return checks
    })
    ipcMain.handle(CH.finishGuide, (event, id: unknown, value: unknown) => {
      const guide = this.requireGuide(event, id)
      if (
        guide.finished ||
        !guide.checkedWorkspace ||
        this.conversation.isUnavailable ||
        guide.checkedWorkspace !== this.conversation.workspaceIdentity
      )
        throw new Error('pet_guide_check_required')
      return this.saveProfile(value, true)
    })
    ipcMain.handle(CH.guideAction, (event, id: unknown, action: unknown) => {
      this.requireGuide(event, id)
      if (action === 'model') {
        this.options.openSettings('aiModel')
      } else if (action === 'dismiss') {
        this.guide = undefined
        this.publish()
      } else throw new Error('pet_invalid_request')
    })
    ipcMain.handle(SETTINGS.settings, (event) => {
      guard(event)
      return this.preferences
    })
    ipcMain.handle(SETTINGS.configure, (event, changes: unknown) => {
      guard(event)
      return this.configure(petSettingsChange.parse(changes))
    })
    ipcMain.handle(SETTINGS.locate, (event) => {
      guard(event)
      this.locate()
    })
    ipcMain.handle(CH.init, async (event) => {
      this.requirePet(event)
      // Show first-run setup even if a workspace takes time to reconnect.
      if (this.guide) this.publish()
      await this.conversation.connect()
      this.requirePet(event)
      void this.refreshSuggestions()
      return this.snapshot()
    })
    ipcMain.handle(CH.expand, async (event, open: unknown) => {
      this.requirePet(event)
      if (typeof open !== 'boolean') throw new Error('pet_invalid_request')
      this.expand(open)
      if (open) {
        await this.conversation.connect()
        void this.refreshSuggestions()
      }
    })
    ipcMain.handle(CH.dictate, async (event, scope: unknown) => {
      this.requirePet(event, scope)
      if (!this.expanded || this.recording) throw new Error('pet_busy')
      const controller = new AbortController()
      this.recording = controller
      try {
        const text = await dictateLocally(this.options.lang(), controller.signal)
        this.requirePet(event, scope)
        if (controller.signal.aborted || !this.expanded) throw new Error('pet_voice_cancelled')
        return text
      } finally {
        if (this.recording === controller) this.recording = undefined
      }
    })
    ipcMain.on(CH.cancelDictation, (event) => {
      if (this.isPet(event)) this.cancelSpeech()
    })
    ipcMain.on(CH.fitPanel, (event, height: unknown) => {
      if (
        !this.expanded ||
        !this.isPet(event) ||
        typeof height !== 'number' ||
        !Number.isFinite(height)
      )
        return
      const next = Math.max(120, Math.min(380, Math.ceil(height)))
      if (next === this.panelHeight) return
      this.panelHeight = next
      this.position()
    })
    ipcMain.handle(CH.board, async (event, scope: unknown, value: unknown) => {
      this.requirePet(event, scope)
      if (!this.expanded || !this.options.botEnabled()) throw new Error('bot_disabled')
      const command = petBoardCommand.parse(value)
      return readPetBoard(
        this.options.bot(),
        command,
        (workspaceId) => {
          this.requirePet(event, scope)
          if (
            this.domain !== this.options.domain() ||
            workspaceId !== this.conversation.workspaceIdentity
          )
            throw new Error('pet_context_changed')
        },
        this.boardFocus,
      )
    })
    ipcMain.handle(CH.drop, async (event, scope: unknown, paths: unknown) => {
      this.requirePet(event, scope)
      const files = petDroppedPaths.safeParse(paths)
      if (!files.success) throw new Error('pet_invalid_file')
      this.expand(true)
      await this.conversation.addFiles(String(scope), files.data, this.conversation.hasActiveTask)
      this.publish()
    })
    ipcMain.handle(CH.action, async (event, scope: unknown, value: unknown) => {
      this.requirePet(event, scope)
      const command = parsePetCommand(value)
      if (!this.expanded && command.kind !== 'showNotice') throw new Error('pet_panel_closed')
      switch (command.kind) {
        case 'capture':
          await this.capture(String(scope), command.source)
          break
        case 'quote':
          await this.conversation.prepareMaterial(String(scope), () =>
            textMaterial('text', command.text, this.zh),
          )
          break
        case 'dismissSuggestion':
          this.suggestions.dismiss(command.id)
          break
        case 'acceptSuggestion':
          await this.acceptSuggestion(String(scope), command.id)
          break
        case 'chooseFiles': {
          const result = await dialog.showOpenDialog(this.win!, {
            properties: ['openFile', 'multiSelections'],
            title: this.zh ? '添加任务文件' : 'Attach files',
          })
          this.requirePet(event, scope)
          if (!result.canceled && result.filePaths.length)
            await this.conversation.addFiles(
              String(scope),
              petDroppedPaths.parse(result.filePaths),
              this.conversation.hasActiveTask,
            )
          break
        }
        case 'settings':
          this.expand(false)
          this.options.openSettings('experiments')
          break
        case 'openHome':
          if (this.conversation.isUnavailable) await this.options.openHome()
          else await this.conversation.command(String(scope), command)
          this.expand(false)
          break
        case 'openBot':
          if (!this.options.botEnabled()) throw new Error('bot_disabled')
          await this.options.openBot()
          this.expand(false)
          break
        case 'retryLoad':
          await this.conversation.connect()
          break
        case 'showNotice':
        case 'dismissNotice': {
          const notice = this.alerts.current
          if (notice?.id !== command.id || notice.domain !== this.options.domain())
            throw new Error('pet_stale_task')
          if (command.kind === 'showNotice') {
            if (notice.taskId) await this.options.openTask(notice.taskId)
            else await this.options.openBot(notice.botId)
            this.expand(false)
          }
          this.alerts.consume(notice.id)
          break
        }
        default:
          await this.conversation.command(String(scope), command)
          if (command.kind === 'artifact') this.expand(false)
      }
      this.publish()
    })
    ipcMain.on(CH.menu, (event) => {
      if (this.isPet(event)) this.popup()
    })
    ipcMain.on(CH.pointer, (event, pass: unknown) => {
      if (this.isPet(event) && typeof pass === 'boolean' && !this.dragOffset) this.setMouse(pass)
    })
    ipcMain.on(CH.drag, (event, phase: unknown) => {
      if (!this.isPet(event)) return
      const cursor = screen.getCursorScreenPoint()
      if (phase === 'start' && this.win && this.layout) {
        const { dog } = this.layout
        const bounds = this.win.getBounds()
        this.dragOffset = {
          x: cursor.x - (bounds.x + dog.x + dog.width / 2),
          y: cursor.y - (bounds.y + dog.y + dog.height / 2),
        }
        this.setMouse(false)
      } else if (phase === 'cancel') {
        this.dragOffset = undefined
      } else if (this.dragOffset && (phase === 'move' || phase === 'end')) {
        this.anchor = {
          x: Math.round(cursor.x - this.dragOffset.x),
          y: Math.round(cursor.y - this.dragOffset.y),
        }
        this.position()
        if (phase === 'end') {
          this.dragOffset = undefined
          this.savePosition()
        }
      }
    })
  }

  get enabled() {
    return this.preferences.enabled
  }
  private get zh() {
    return /^zh/i.test(this.options.lang())
  }

  start() {
    const settings = readAppSettings(this.options.settingsPath())
    this.preferences = petPreferences(settings.desktopPet)
    this.anchor = storedPoint(settings.desktopPetPosition)
    screen.on('display-removed', this.reposition)
    screen.on('display-metrics-changed', this.reposition)
    nativeTheme.on('updated', this.schedule)
    if (this.enabled) {
      try {
        this.createWindow()
      } catch {
        this.destroy()
        this.preferences = { ...this.preferences, enabled: false }
      }
    }
  }

  stop() {
    screen.off('display-removed', this.reposition)
    screen.off('display-metrics-changed', this.reposition)
    nativeTheme.off('updated', this.schedule)
    this.destroy()
  }

  private isPet(event: IpcMainInvokeEvent | IpcMainEvent) {
    const contents = this.win && !this.win.isDestroyed() ? this.win.webContents : undefined
    return (
      !!contents &&
      !contents.isDestroyed() &&
      this.enabled &&
      event.sender === contents &&
      event.senderFrame === contents.mainFrame &&
      event.senderFrame.url === this.entry
    )
  }

  private requirePet(event: IpcMainInvokeEvent, ...scope: unknown[]) {
    if (!this.isPet(event)) throw new Error('pet_untrusted_sender')
    if (scope.length && scope[0] !== this.conversation.token) throw new Error('pet_context_changed')
  }

  private requireGuide(event: IpcMainInvokeEvent, id: unknown) {
    this.requirePet(event)
    if (
      !this.expanded ||
      !this.guide ||
      this.guide.id !== id ||
      this.domain !== this.options.domain()
    )
      throw new Error('pet_context_changed')
    return this.guide
  }

  private saveProfile(value: unknown, finish: boolean) {
    const next = saveAssistantProfile(
      this.options.settingsPath(),
      this.options.domain(),
      value,
      finish,
    )
    this.profile = next
    if (this.guide) {
      if (finish) this.guide.finished = true
      else this.guide = { id: randomUUID() }
    }
    this.options.shell()?.send(SETTINGS.profileChanged, next)
    this.publish()
    return next
  }

  private configure(changes: Partial<PetPreferences>) {
    const prior = this.preferences
    const next = petPreferences({ ...this.preferences, ...changes })
    writeAppSetting(this.options.settingsPath(), 'desktopPet', next)
    this.preferences = next
    if (!next.alerts || next.suggestions === false) this.resetSuggestions()
    else if (this.win) void this.refreshSuggestions()
    if (!next.alerts) this.alerts.clear()
    if (next.enabled) {
      try {
        if (!this.win) this.createWindow()
        else {
          this.position()
          this.schedule()
        }
      } catch (error) {
        if (!prior.enabled) this.destroy()
        this.preferences = prior
        writeAppSetting(this.options.settingsPath(), 'desktopPet', prior)
        throw error
      }
    } else this.destroy()
    this.options.shell()?.send(SETTINGS.settingsChanged, next)
    this.options.syncTray()
    return next
  }

  private createWindow() {
    if (this.win || !this.enabled) return
    this.domain = this.options.domain()
    this.profile = readAssistantProfile(this.options.settingsPath(), this.domain)
    this.guide = this.profile.initialized ? undefined : { id: randomUUID() }
    this.expanded = !!this.guide
    this.hasBot = this.options.botEnabled()
    const entry = process.env.ELECTRON_RENDERER_URL
      ? new URL('/desktop-pet.html', process.env.ELECTRON_RENDERER_URL).href
      : pathToFileURL(join(__dirname, '../renderer/desktop-pet.html')).href
    this.entry = entry
    const win = new BrowserWindow({
      width: 192,
      height: 192,
      show: false,
      frame: false,
      transparent: true,
      hasShadow: false,
      resizable: false,
      maximizable: false,
      minimizable: false,
      fullscreenable: false,
      alwaysOnTop: true,
      skipTaskbar: true,
      title: this.zh ? '大狗桌宠' : 'Desktop BigDog',
      webPreferences: {
        preload: join(__dirname, '../preload/desktop-pet.js'),
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
        webviewTag: false,
        backgroundThrottling: true,
      },
    })
    this.win = win
    for (const contents of webContents.getAllWebContents()) this.listenForSelection(contents)
    app.on('web-contents-created', this.onContents)
    this.hintTimer = setInterval(() => void this.refreshSuggestions(), 30_000)
    this.hintTimer.unref?.()
    win.setMenu(null)
    win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
    win.webContents.on('will-navigate', (event) => event.preventDefault())
    win.webContents.on('will-attach-webview', (event) => event.preventDefault())
    win.on('closed', () => {
      if (this.win === win) this.disposeBinding()
    })
    win.on('blur', () => {
      this.cancelSpeech()
      if (this.dragOffset) {
        this.dragOffset = undefined
        this.savePosition()
      }
    })
    this.position()
    this.unwatch = this.options.store().onTaskChanged((id) => this.taskChanged(id))
    this.unwatchSessions = this.options.onSessionsChanged(() => {
      const bound = this.conversation.boundSession
      if (bound && !this.options.active(bound)) this.rebind()
    })
    win.once('ready-to-show', () => {
      if (win !== this.win || win.isDestroyed()) return
      win.showInactive()
      // Some packaged Windows builds lose the floating level during the
      // initial non-activating show. Restore it without moving keyboard focus.
      if (process.platform === 'win32' && !win.isAlwaysOnTop())
        win.setAlwaysOnTop(true, 'pop-up-menu')
    })
    void win.loadURL(entry).catch(() => {
      if (this.win === win && !win.isDestroyed()) {
        try {
          this.configure({ enabled: false })
        } catch {
          this.destroy()
        }
      }
    })
  }

  private disposeBinding() {
    this.guide = undefined
    this.profile = undefined
    app.off('web-contents-created', this.onContents)
    for (const dispose of this.keyHandlers.values()) dispose()
    this.keyHandlers.clear()
    this.cancelSpeech()
    this.resetSuggestions()
    if (this.hintTimer) clearInterval(this.hintTimer)
    this.hintTimer = undefined
    if (this.timer) clearTimeout(this.timer)
    this.timer = undefined
    this.unwatch?.()
    this.unwatch = undefined
    this.unwatchSessions?.()
    this.unwatchSessions = undefined
    this.conversation.clear()
    this.win = undefined
    this.alerts.clear()
    this.dragOffset = undefined
    this.ignoreMouse = false
    this.layout = undefined
    this.lastBounds = undefined
    this.expanded = false
  }

  private destroy() {
    const win = this.win
    this.disposeBinding()
    if (win && !win.isDestroyed()) win.destroy()
  }

  private setMouse(pass: boolean) {
    if (!this.win || this.ignoreMouse === pass || process.platform === 'linux') return
    this.win.setIgnoreMouseEvents(pass, { forward: true })
    this.ignoreMouse = pass
  }

  private reposition = () => this.position()
  private position() {
    if (!this.win || this.win.isDestroyed()) return
    const screenArea = this.anchor
      ? screen.getDisplayNearestPoint(this.anchor)
      : screen.getPrimaryDisplay()
    const placement = placePet(
      screenArea.workArea,
      this.anchor,
      this.preferences.size,
      this.expanded,
      this.panelHeight,
    )
    if (!this.expanded || !this.anchor) this.anchor = placement.center
    const before = this.lastBounds
    const { bounds, layout } = placement
    const layoutChanged =
      this.layout?.dog.x !== layout.dog.x ||
      this.layout?.dog.y !== layout.dog.y ||
      this.layout?.dog.width !== layout.dog.width ||
      this.layout?.direction !== layout.direction ||
      this.layout?.panel?.height !== layout.panel?.height
    const resized = !before || before.width !== bounds.width || before.height !== bounds.height
    this.layout = layout
    this.lastBounds = bounds
    if (resized) this.win.setBounds(bounds)
    else if (before.x !== bounds.x || before.y !== bounds.y)
      this.win.setPosition(bounds.x, bounds.y)
    if (resized || layoutChanged) this.publish()
  }

  private savePosition() {
    if (!this.anchor) return
    try {
      writeAppSetting(this.options.settingsPath(), 'desktopPetPosition', this.anchor)
    } catch {
      /* Keep the in-memory position when the preferences file is unavailable. */
    }
  }

  locate() {
    if (!this.enabled) return
    if (this.guide?.finished) this.guide = undefined
    this.cancelSpeech()
    this.anchor = undefined
    this.expanded = false
    this.createWindow()
    this.setMouse(false)
    this.position()
    this.savePosition()
    this.win?.showInactive()
  }

  private expand(open: boolean) {
    if (!this.win || this.win.isDestroyed()) return
    if (!open) {
      if (this.guide?.finished) this.guide = undefined
      this.cancelSpeech()
      this.intakeError = undefined
      this.boardFocus = undefined
    }
    this.expanded = open
    this.setMouse(false)
    this.position()
    if (open) {
      this.win.show()
      this.win.focus()
    }
  }

  workspaceChanged(id: string) {
    if (
      this.win &&
      this.conversation.workspaceIdentity &&
      this.conversation.workspaceIdentity !== id &&
      !this.domain
    )
      this.rebind()
  }
  identityChanged() {
    this.options
      .shell()
      ?.send(
        SETTINGS.profileChanged,
        readAssistantProfile(this.options.settingsPath(), this.options.domain()),
      )
    if (this.win && this.domain !== this.options.domain()) this.rebind()
    else this.schedule()
  }
  botChanged(enabled: boolean) {
    this.hasBot = enabled
    if (!enabled) this.alerts.clearBot()
    if (this.win) void this.refreshSuggestions()
    this.schedule()
  }
  private rebind() {
    this.cancelSpeech()
    this.resetSuggestions()
    this.boardFocus = undefined
    this.intakeError = undefined
    const domain = this.options.domain()
    if (this.domain !== domain) {
      this.profile = readAssistantProfile(this.options.settingsPath(), domain)
      this.guide = this.profile.initialized ? undefined : { id: randomUUID() }
    } else if (this.guide) this.guide.checkedWorkspace = undefined
    this.domain = domain
    this.alerts.clear()
    this.conversation.clear()
    this.publish()
    void this.conversation.connect().then(() => this.refreshSuggestions())
  }

  private taskChanged(id: string) {
    if (!this.win) return
    if (this.options.domain() !== this.domain) return this.rebind()
    const store = this.options.store()
    store.assertVisible(id)
    const task = store.get(id)
    if (this.conversation.boundSession === task.sessionId) {
      this.conversation.reloadTask()
      return
    }
    if (!this.preferences.alerts || !this.options.active(task.sessionId)) return
    if (this.alerts.task(task, this.domain)) this.schedule()
  }

  botNotice(botId: string, reminder: boolean) {
    if (!this.win || !this.preferences.alerts || this.options.domain() !== this.domain) return
    this.alerts.bot(botId, reminder, this.domain)
    this.schedule()
  }

  private popup() {
    const win = this.win
    if (!win) return
    const zh = this.zh
    Menu.buildFromTemplate([
      {
        label: this.expanded
          ? zh
            ? '收起指令栏'
            : 'Collapse quick entry'
          : zh
            ? '给大狗下指令'
            : 'Give a command',
        click: () => this.expand(!this.expanded),
      },
      {
        label: zh ? '打开大狗 Office' : 'Open BigDog Office',
        click: () => {
          void this.options.openHome(this.conversation.boundSession).catch(() => {})
        },
      },
      { type: 'separator' },
      {
        label: zh ? '任务与 Bot 提醒' : 'Task and Bot alerts',
        type: 'checkbox',
        checked: this.preferences.alerts,
        click: (item) => this.configure({ alerts: item.checked }),
      },
      { label: zh ? '回到屏幕右下角' : 'Move to bottom right', click: () => this.locate() },
      {
        label: zh ? 'AI 模型设置' : 'AI model settings',
        click: () => this.options.openSettings('aiModel'),
      },
      {
        label: zh ? '桌宠设置' : 'Desktop pet settings',
        click: () => this.options.openSettings('experiments'),
      },
      {
        label: zh ? '关闭桌宠' : 'Turn off desktop pet',
        click: () => {
          if (!this.options.shell() && this.conversation.hasActiveTask) {
            void this.options
              .openHome(this.conversation.boundSession)
              .then(() => this.configure({ enabled: false }))
              .catch(() => this.expand(true))
          } else this.configure({ enabled: false })
        },
      },
      { type: 'separator' },
      { label: zh ? '退出大狗 Office' : 'Quit BigDog Office', click: () => app.quit() },
    ]).popup({ window: win })
  }

  private readonly onContents = (_event: Electron.Event, contents: WebContents) =>
    this.listenForSelection(contents)
  private listenForSelection(contents: WebContents) {
    if (this.keyHandlers.has(contents) || contents.isDestroyed()) return
    const handler = (event: Electron.Event, input: Electron.Input) => {
      if (
        !this.win ||
        input.type !== 'keyDown' ||
        input.isAutoRepeat ||
        !input.control ||
        !input.alt ||
        input.meta ||
        input.shift ||
        input.code !== 'KeyG'
      )
        return
      const source = this.options.document()
      if (!source || source.instanceId !== contents.id) return
      event.preventDefault()
      const scope = this.conversation.token
      this.intakeError = undefined
      void this.capture(scope, 'selection', source)
        .catch((error) => {
          if (scope === this.conversation.token)
            this.intakeError =
              error instanceof Error && error.message === 'pet_no_selection'
                ? 'pet_no_selection'
                : 'pet_source_changed'
        })
        .finally(() => {
          if (scope !== this.conversation.token || !this.win) return
          this.expand(true)
          this.publish()
        })
    }
    const forget = () => this.keyHandlers.delete(contents)
    this.keyHandlers.set(contents, () => {
      if (!contents.isDestroyed()) {
        contents.off('before-input-event', handler)
        contents.off('destroyed', forget)
      }
    })
    contents.on('before-input-event', handler)
    contents.once('destroyed', forget)
  }

  private cancelSpeech() {
    this.recording?.abort()
    this.recording = undefined
  }

  private async capture(
    scope: string,
    kind: 'clipboard' | 'document' | 'selection',
    source?: DocumentContextSource,
  ) {
    this.intakeError = undefined
    await this.conversation.prepareMaterial(scope, () => {
      if (kind === 'clipboard') return textMaterial(kind, clipboard.readText(), this.zh)
      return documentMaterial(
        kind,
        source ?? this.options.document(),
        this.options.contexts(),
        this.zh,
      )
    })
  }

  private resetSuggestions() {
    this.hintEpoch++
    this.lastRecent = 0
    this.recent = undefined
    this.suggestions.clear()
  }

  private async documentDirty(source: DocumentContextSource) {
    // A blank untitled editor has no path but may have no edits at all.
    const changed = await source.adapter.taskDirty?.().catch(() => undefined)
    return changed ?? (!!source.path && source.dirty())
  }
  private async refreshSuggestions() {
    const workspace = this.conversation.workspaceIdentity
    if (
      !this.win ||
      !workspace ||
      !this.preferences.alerts ||
      this.preferences.suggestions === false ||
      this.domain !== this.options.domain()
    )
      return
    const epoch = ++this.hintEpoch
    const now = Date.now()
    try {
      if (now - this.lastRecent >= 120000) {
        const sessions = await this.options.runtime().listSessions(workspace)
        if (epoch !== this.hintEpoch || workspace !== this.conversation.workspaceIdentity) return
        this.lastRecent = now
        this.recent = undefined
        for (const session of sessions.slice(0, 12)) {
          if (
            session.workspaceId !== workspace ||
            session.id === this.conversation.boundSession ||
            !this.options.active(session.id)
          )
            continue
          const task = this.options.store().currentForSession(session.id)
          if (task && needsFollowUp(task, now)) {
            this.recent = task
            break
          }
        }
      }
      if (
        this.recent &&
        (!this.options.active(this.recent.sessionId) ||
          this.options.store().currentForSession(this.recent.sessionId)?.id !== this.recent.id)
      )
        this.recent = undefined
      if (this.recent) this.recent = this.options.store().get(this.recent.id)
      const source = this.options.document()
      const dirty = source?.available() ? await this.documentDirty(source) : false
      if (
        epoch !== this.hintEpoch ||
        workspace !== this.conversation.workspaceIdentity ||
        this.domain !== this.options.domain()
      )
        return
      const doc =
        source?.available() && source.captureCurrent?.() !== false
          ? { instanceId: source.instanceId, path: source.path, name: source.name, dirty }
          : undefined
      const due = this.hasBot ? this.options.upcoming(workspace, now) : undefined
      if (this.suggestions.refresh(now, doc, due, this.recent)) this.schedule()
    } catch {
      if (epoch === this.hintEpoch) {
        this.resetSuggestions()
        this.schedule()
      }
    }
  }

  private async acceptSuggestion(scope: string, id: string) {
    const item = this.suggestions.current
    if (item?.id !== id || this.domain !== this.options.domain())
      throw new Error('pet_stale_suggestion')
    if (item.kind === 'document') {
      const doc = this.options.document()
      if (
        !doc ||
        doc.instanceId !== item.documentId ||
        !(await this.documentDirty(doc)) ||
        item.key !== 'document:' + doc.instanceId + ':' + (doc.path ?? '')
      )
        throw new Error('pet_stale_suggestion')
      await this.capture(scope, 'document', doc)
    } else if (item.kind === 'due') {
      const due = this.options.botEnabled()
        ? this.options.upcoming(this.conversation.workspaceIdentity, Date.now())
        : undefined
      if (!due || due.id !== item.itemId || due.revision !== item.revision)
        throw new Error('pet_stale_suggestion')
      this.boardFocus = item.itemId
    } else if (item.taskId) {
      const store = this.options.store()
      store.assertVisible(item.taskId)
      const task = store.get(item.taskId)
      if (
        task.revision !== item.revision ||
        !this.options.active(task.sessionId) ||
        store.currentForSession(task.sessionId)?.id !== task.id ||
        !needsFollowUp(task, Date.now())
      )
        throw new Error('pet_stale_suggestion')
      await this.options.openTask(item.taskId)
      this.expand(false)
    }
    if (this.suggestions.current?.id === item.id) this.suggestions.dismiss(item.id)
  }

  private snapshot(): PetSnapshot {
    const notice = this.alerts.current
    return {
      ...this.conversation.view(this.expanded),
      assistantName: this.profile?.assistantName,
      ...(this.expanded && this.guide && this.profile
        ? { guide: { id: this.guide.id, profile: this.profile } }
        : {}),
      lang: this.options.lang(),
      dark: nativeTheme.shouldUseDarkColors,
      serial: ++this.serial,
      layout: this.layout!,
      preferences: this.preferences,
      voiceAvailable: process.platform === 'win32',
      ...(this.expanded && this.intakeError ? { intakeError: this.intakeError } : {}),
      ...(!notice &&
      !this.conversation.hasActiveTask &&
      !this.conversation.isUnavailable &&
      this.preferences.alerts &&
      this.preferences.suggestions !== false
        ? { suggestion: this.suggestions.view(this.expanded) }
        : {}),
      botEnabled: this.hasBot,
      ...(notice
        ? {
            notice: {
              id: notice.id,
              kind: notice.kind,
              count: this.alerts.count,
              work: notice.work,
            },
          }
        : {}),
    }
  }
  private publish() {
    if (
      this.win &&
      !this.win.isDestroyed() &&
      this.layout &&
      !this.win.webContents.isDestroyed() &&
      this.win.webContents.getURL() === this.entry
    )
      this.win.webContents.send(CH.state, this.snapshot())
  }
  schedule = () => {
    if (!this.win || this.timer) return
    this.timer = setTimeout(() => {
      this.timer = undefined
      if (this.win && this.domain !== this.options.domain()) this.rebind()
      else this.publish()
    }, 65)
    this.timer.unref?.()
  }
}

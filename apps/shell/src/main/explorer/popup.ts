import { app, BrowserWindow, ipcMain, screen } from 'electron'
import { join } from 'node:path'
import { EXPLORER_NOTICE_CHANNELS as channels } from '../../shared/explorer-notice-channels'
import type { ExplorerNotice, ExplorerNoticeAction } from '../../shared/explorer'

/** Non-activating until clicked. Only indices, never paths, travel back over IPC. */
export class ExplorerPopupWindow {
  private win?: BrowserWindow
  private loaded = false
  constructor(
    private readonly act: (id: string, action: ExplorerNoticeAction, index: number) => void,
  ) {
    ipcMain.on(channels.action, (event, id, action, index) => {
      const wc = this.win?.webContents
      if (
        !wc ||
        wc !== event.sender ||
        event.senderFrame !== wc.mainFrame ||
        typeof id !== 'string' ||
        !Number.isSafeInteger(index)
      )
        return
      if (['open', 'reveal', 'session', 'close', 'cancel'].includes(action))
        this.act(id, action, index)
    })
  }
  private rows: ExplorerNotice[] = []
  update(rows: ExplorerNotice[]) {
    this.rows = rows
    if (!rows.length) {
      this.close()
      return
    }
    if (this.win) {
      this.paint()
      return
    }
    const win = (this.win = new BrowserWindow({
      width: 392,
      height: 166,
      show: false,
      frame: false,
      skipTaskbar: true,
      resizable: false,
      alwaysOnTop: true,
      autoHideMenuBar: true,
      backgroundColor: '#f6f8fc',
      webPreferences: {
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: true,
        preload: join(__dirname, '../preload/explorer.js'),
      },
    }))
    win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
    win.webContents.on('will-navigate', (e) => e.preventDefault())
    win.once('closed', () => {
      if (this.win === win) {
        this.loaded = false
        this.win = undefined
      }
    })
    win.webContents.on('did-finish-load', () => {
      if (this.win === win) {
        this.loaded = true
        this.paint()
      }
    })
    const url = !app.isPackaged && process.env.ELECTRON_RENDERER_URL
    void (
      url
        ? win.loadURL(url + '/explorer.html')
        : win.loadFile(join(__dirname, '../renderer/explorer.html'))
    ).catch(() => {
      if (this.win === win) this.close()
    })
  }
  private paint() {
    if (!this.loaded || !this.win || !this.rows.length) return
    const area = screen.getDisplayNearestPoint(screen.getCursorScreenPoint()).workArea
    const width = Math.min(392, area.width - 20)
    const height = Math.min(170 * this.rows.length, 510, area.height - 24)
    this.win.setBounds({
      x: area.x + area.width - width - 12,
      y: area.y + area.height - height - 12,
      width,
      height,
    })
    this.win.webContents.send(channels.notices, this.rows)
    this.win.showInactive()
  }
  close() {
    const win = this.win
    this.win = undefined
    this.loaded = false
    if (win && !win.isDestroyed()) win.destroy()
  }
}

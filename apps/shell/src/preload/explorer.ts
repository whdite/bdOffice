import { contextBridge, ipcRenderer } from 'electron'
import { EXPLORER_NOTICE_CHANNELS as c } from '../shared/explorer-notice-channels'
import type { ExplorerPopup, ExplorerNotice } from '../shared/explorer'
const api: ExplorerPopup = {
  subscribe(callback) {
    const listener = (_event: Electron.IpcRendererEvent, rows: ExplorerNotice[]) => callback(rows)
    ipcRenderer.on(c.notices, listener)
    return () => {
      ipcRenderer.removeListener(c.notices, listener)
    }
  },
  act: (id, action, index = 0) => ipcRenderer.send(c.action, id, action, index),
}
contextBridge.exposeInMainWorld('bigDogExplorerNotice', api)

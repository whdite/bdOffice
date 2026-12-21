import { contextBridge, ipcRenderer, webUtils, type IpcRendererEvent } from 'electron'
import { PET_CHANNELS as CH, type DesktopPetApi, type PetSnapshot } from '../shared/desktop-pet-api'

// This isolated entry must never expose the Shell's settings, clipboard or arbitrary path APIs.
const api: DesktopPetApi = {
  checkGuide: (id) => ipcRenderer.invoke(CH.checkGuide, id),
  finishGuide: (id, value) => ipcRenderer.invoke(CH.finishGuide, id, value),
  guideAction: (id, action) => ipcRenderer.invoke(CH.guideAction, id, action),
  init: () => ipcRenderer.invoke(CH.init),
  onState(handler) {
    const listener = (_event: IpcRendererEvent, snapshot: PetSnapshot) => handler(snapshot)
    ipcRenderer.on(CH.state, listener)
    return () => ipcRenderer.removeListener(CH.state, listener)
  },
  command: (scope, action) => ipcRenderer.invoke(CH.action, scope, action),
  board: (scope, action) => ipcRenderer.invoke(CH.board, scope, action),
  drop: (scope, files) =>
    ipcRenderer.invoke(
      CH.drop,
      scope,
      files.map((f) => webUtils.getPathForFile(f)),
    ),
  expand: (open) => ipcRenderer.invoke(CH.expand, open),
  fitPanel: (height) => ipcRenderer.send(CH.fitPanel, height),
  dictate: (scope) => ipcRenderer.invoke(CH.dictate, scope),
  cancelDictation: () => ipcRenderer.send(CH.cancelDictation),
  menu: () => ipcRenderer.send(CH.menu),
  pointer: (pass) => ipcRenderer.send(CH.pointer, pass),
  drag: (phase) => ipcRenderer.send(CH.drag, phase),
}
contextBridge.exposeInMainWorld('desktopPet', api)

import { contextBridge, ipcRenderer } from 'electron'
import { FILE_PREVIEW_CHANNELS as CH, type FilePreviewApi } from '../shared/file-preview-api'
const api: FilePreviewApi = {
  init: () => ipcRenderer.invoke(CH.init),
  load: (index) => ipcRenderer.invoke(CH.load, index),
  reveal: (index) => ipcRenderer.invoke(CH.reveal, index),
  decodeInput: () => ipcRenderer.invoke(CH.decodeInput),
  decodeResult: (result) => ipcRenderer.invoke(CH.decodeResult, result),
}
contextBridge.exposeInMainWorld('filePreview', api)

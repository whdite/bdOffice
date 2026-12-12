import { app, dialog, ipcMain } from 'electron'
import { showOpenDialogWithMemory } from '@genoffice/electron-utils'
import {
  UserSlideTemplateStore,
  type OpenUserTemplate,
} from '@genoffice/pipelines/slides/user-templates'
import { buildRenderSlide } from '@genoffice/pptx-render'
import { hostWindowFor, getFontMetrics, makeMediaResolver } from './session-state'

let store: UserSlideTemplateStore | undefined
export const userSlideTemplates = () =>
  (store ??= new UserSlideTemplateStore(app.getPath('userData')))
const previews = new Map<string, Promise<OpenUserTemplate>>()

function previewSource(id: string) {
  let pending = previews.get(id)
  if (!pending) {
    pending = userSlideTemplates()
      .open(id)
      .catch((error: unknown) => {
        previews.delete(id)
        throw error
      })
    previews.set(id, pending)
    if (previews.size > 3) previews.delete(previews.keys().next().value!)
  }
  return pending
}

function errorMessage(error: unknown) {
  return error instanceof Error ? error.message : String(error)
}

export function registerUserTemplateIpc() {
  ipcMain.handle('slides:user-templates-list', () => userSlideTemplates().list())
  ipcMain.handle('slides:user-templates-import', async (event) => {
    try {
      const result = await showOpenDialogWithMemory(dialog, hostWindowFor(event.sender), {
        properties: ['openFile'],
        filters: [{ name: 'PowerPoint', extensions: ['pptx', 'potx'] }],
      })
      if (result.canceled || !result.filePaths[0]) return { cancelled: true }
      return { template: await userSlideTemplates().importFile(result.filePaths[0]) }
    } catch (error) {
      return { error: errorMessage(error) }
    }
  })
  ipcMain.handle('slides:user-templates-rename', async (_event, id: string, name: string) => {
    try {
      const template = await userSlideTemplates().rename(id, name)
      previews.delete(id)
      return { template }
    } catch (error) {
      return { error: errorMessage(error) }
    }
  })
  ipcMain.handle('slides:user-templates-remove', async (_event, id: string) => {
    try {
      await userSlideTemplates().remove(id)
      previews.delete(id)
      return { ok: true }
    } catch (error) {
      return { error: errorMessage(error) }
    }
  })
  ipcMain.handle('slides:user-template-preview', async (_event, id: string, layoutId: string) => {
    try {
      const source = await previewSource(id)
      const variant = source.variants.get(layoutId)
      if (!variant) return null
      return buildRenderSlide(variant.preview, source.template.size, {
        fitWidthPx: 480,
        metrics: getFontMetrics(),
        media: makeMediaResolver(source.opened, variant.sourceSlidePath),
      })
    } catch {
      return null
    }
  })
}

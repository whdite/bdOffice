import type { DragEvent } from 'react'
import { referencePathKey } from './workspace-chat-files'

export const DRAG_PATHS_MIME = 'application/x-genoffice-paths'
export const DRAG_ROOT_MIME = 'application/x-bigdog-folder-root'

/** Only drags started in this renderer can request a move. OS drops are references. */
let source: readonly string[] | undefined
export function beginPathDrag(event: DragEvent, paths: string[], root = false) {
  source = paths.slice()
  event.dataTransfer.setData(DRAG_PATHS_MIME, JSON.stringify(source))
  if (root) event.dataTransfer.setData(DRAG_ROOT_MIME, '1')
  event.dataTransfer.effectAllowed = root ? 'copy' : 'copyMove'
  window.addEventListener('dragend', clearDrag, { once: true })
  window.addEventListener('drop', clearDrag, { once: true, capture: true })
}
function clearDrag() {
  const old = source
  window.setTimeout(() => {
    if (source === old) source = undefined
  }, 0)
  window.removeEventListener('dragend', clearDrag)
  window.removeEventListener('drop', clearDrag, true)
}
export function internalPaths(data: DataTransfer) {
  if (!source || !data.types.includes(DRAG_PATHS_MIME)) return []
  return data.getData(DRAG_PATHS_MIME) === JSON.stringify(source) ? source.slice() : []
}
export const hasPathDrag = (data: DataTransfer) => !!source && data.types.includes(DRAG_PATHS_MIME)
export const canMoveDrag = (data: DataTransfer) =>
  hasPathDrag(data) && !data.types.includes(DRAG_ROOT_MIME)
export const canDropInChat = (data: DataTransfer) =>
  data.types.includes('Files') || hasPathDrag(data)
export const droppedPaths = (data: DataTransfer) =>
  hasPathDrag(data)
    ? internalPaths(data)
    : Array.from(data.files)
        .map((f) => window.aiOffice.pathForFile(f))
        .filter(Boolean)

export function absoluteBrowserPath(path: string, root: string) {
  if (/^(?:[a-z]:[\\/]|\/|\\\\)/i.test(path) || !root) return path
  const sep = root.includes('\\') ? '\\' : '/'
  return root.replace(/[\\/]+$/, '') + sep + path.replace(/[\\/]/g, sep)
}
export function browserParent(path: string) {
  const i = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'))
  return i === 0 || (i === 2 && path[1] === ':') ? path.slice(0, i + 1) : path.slice(0, i)
}
export const browserName = (path: string) => path.split(/[\\/]/).pop() || path

export function relocateBrowserPath(path: string, root: string, from: string, to?: string) {
  const key = referencePathKey(path, root),
    old = referencePathKey(from)
  if (key !== old && !key.startsWith(old + '/')) return path
  if (!to) return undefined
  const full = absoluteBrowserPath(path, root)
  return to + full.slice(from.length)
}

import {
  FILE_CAPABILITIES,
  mobileDocumentType,
  fileCapability,
} from '@genoffice/file-parse/file-types'
const documentTypes = new Set(
  FILE_CAPABILITIES.flatMap((cap) => (cap.mobileDocument ? [cap.mobileDocument] : [])),
)

export function documentFileType(artifact) {
  return mobileDocumentType(String(artifact?.name || ''), String(artifact?.mime || ''))
}
export function artifactCapability(artifact) {
  return fileCapability(String(artifact?.name || ''))
}

/** App's openDocument ignores fileType, so the local file must carry a safe extension. */
export async function ensureDocumentExtension(filePath, type, runtime, makeId) {
  if (!documentTypes.has(type) || typeof filePath !== 'string' || !filePath)
    throw new Error('UNSUPPORTED_DOCUMENT')
  if (filePath.toLowerCase().endsWith('.' + type)) return filePath
  if (!runtime?.io?.resolveLocalFileSystemURL) throw new Error('DOCUMENT_PATH_FAILED')
  const id = makeId()
  if (!/^[a-zA-Z0-9_-]{1,128}$/.test(id)) throw new Error('DOCUMENT_PATH_FAILED')
  try {
    const entry = await new Promise((resolve, reject) =>
      runtime.io.resolveLocalFileSystemURL(filePath, resolve, reject),
    )
    const parent = await new Promise((resolve, reject) => entry.getParent(resolve, reject))
    const renamed = await new Promise((resolve, reject) =>
      entry.moveTo(parent, `bigdog-${id}.${type}`, resolve, reject),
    )
    const path = renamed.toLocalURL()
    if (typeof path !== 'string' || !path.toLowerCase().endsWith('.' + type))
      throw new Error('DOCUMENT_PATH_FAILED')
    return path
  } catch {
    throw new Error('DOCUMENT_PATH_FAILED')
  }
}

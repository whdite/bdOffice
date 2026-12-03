import type { WorkspaceFileType } from './workspace-agent-api'

const extensions = {
  docx: 'docx',
  pptx: 'pptx',
  xlsx: 'xlsx',
  xlsm: 'xlsm',
  pdf: 'pdf',
  txt: 'txt',
  md: 'md',
  markdown: 'md',
  html: 'html',
  htm: 'html',
  csv: 'csv',
  json: 'json',
  png: 'png',
  jpg: 'jpg',
  jpeg: 'jpeg',
  webp: 'webp',
} as const satisfies Record<string, WorkspaceFileType>

export function workspaceTypeForExtension(extension: string) {
  const key = extension.toLowerCase()
  return Object.hasOwn(extensions, key) ? extensions[key as keyof typeof extensions] : undefined
}

/** Attachments expose a display name on both the host and renderer. */
export function attachmentFileType(name: string) {
  const leaf = name.split(/[\\/]/u).pop() ?? ''
  const dot = leaf.lastIndexOf('.')
  return dot > 0 ? workspaceTypeForExtension(leaf.slice(dot + 1)) : undefined
}

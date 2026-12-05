import type { FileCapabilityInfo } from '@genoffice/file-parse/file-types'

export interface PreviewFileEntry {
  name: string
  path: string
  sizeBytes: number
  mtimeMs: number
  capabilities: FileCapabilityInfo
}
export interface FilePreviewState {
  entries: PreviewFileEntry[]
  index: number
  omitted: boolean
  zh: boolean
}
export type FilePreviewPayload =
  | {
      entry: PreviewFileEntry
      kind: 'image'
      mime: string
      base64: string
      width?: number
      height?: number
    }
  | { entry: PreviewFileEntry; kind: 'text'; text: string; truncated: boolean }
  | { entry: PreviewFileEntry; kind: 'metadata'; reason?: string }
export interface FilePreviewApi {
  init(): Promise<FilePreviewState>
  load(index: number): Promise<FilePreviewPayload>
  reveal(index: number): Promise<void>
  decodeInput(): Promise<{
    mime: string
    base64: string
    maxDimension: number
    maxBytes: number
  } | null>
  decodeResult(
    result: { base64: string; width: number; height: number } | { error: string },
  ): Promise<void>
}
export const FILE_PREVIEW_CHANNELS = {
  init: 'file-preview:init',
  load: 'file-preview:load',
  reveal: 'file-preview:reveal',
  decodeInput: 'file-preview:decode-input',
  decodeResult: 'file-preview:decode-result',
} as const

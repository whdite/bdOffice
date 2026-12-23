/** Shared, browser-safe file capability catalogue. The extension identifies a
 * candidate format; readers still validate the actual bytes. Nothing in this
 * catalogue authorizes filesystem access or execution of a file. */
export type FileFamily =
  | 'word'
  | 'sheet'
  | 'slides'
  | 'pdf'
  | 'text'
  | 'html'
  | 'image'
  | 'audio'
  | 'video'
  | 'archive'
  | 'other'
export type FileEditor = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html'
export type FileKind =
  | 'wps'
  | 'et'
  | 'dps'
  | 'docx'
  | 'doc'
  | 'dot'
  | 'odt'
  | 'hwp'
  | 'pptx'
  | 'ppt'
  | 'odp'
  | 'xlsx'
  | 'xlsm'
  | 'xls'
  | 'xlsb'
  | 'ods'
  | 'pdf'
  | 'txt'
  | 'md'
  | 'html'
  | 'csv'
  | 'tsv'
  | 'json'
  | 'text'
  | 'png'
  | 'jpg'
  | 'jpeg'
  | 'webp'
  | 'gif'
  | 'bmp'
  | 'svg'
  | 'avif'
  | 'ico'
  | 'directory'
  | 'unknown'
export type FileReadMode = 'document' | 'text' | 'image' | 'none'
export type NativeImportFormat = 'docx' | 'xlsx' | 'pptx'
export type FileImportAdapter =
  'word97' | 'odf-word' | 'hwp' | 'binary-sheet' | 'delimited' | 'ppt97' | 'odf-slides' | 'wps-office'
export interface FileCapability {
  family: FileFamily
  kind: FileKind
  extensions: readonly string[]
  /** The installed editor, or a read-only image viewer. */
  open: FileEditor | 'image' | 'none'
  /** Metadata is always available for a regular file; content preview is separate. */
  preview: 'editor' | 'image' | 'text' | 'metadata'
  read: FileReadMode
  parser: 'office' | 'plain' | 'image' | 'none'
  edit: 'native' | 'import' | 'none'
  /** A derived editable copy, never a byte-for-byte rename of the input. */
  targetFormat?: NativeImportFormat
  importAdapter?: FileImportAdapter
  mime?: string
  /** Raw media that the existing vision transport accepts. Other readable
   * images need a trusted local raster decoder before they go to a model. */
  visionDirect?: boolean
  mobileDocument?: 'doc' | 'docx' | 'xls' | 'xlsx' | 'ppt' | 'pptx' | 'pdf'
  mobilePdfPreview?: boolean
  /** Inbound Bot attachments require independent byte/format validation. */
  botAttachment?: boolean
}

const editor = (
  family: FileFamily,
  kind: FileKind,
  extensions: readonly string[],
  open: FileEditor,
  read: FileReadMode,
  parser: FileCapability['parser'],
  edit: FileCapability['edit'],
  extra: Partial<FileCapability> = {},
): FileCapability => ({
  family,
  kind,
  extensions,
  open,
  preview: 'editor',
  ...(extra.importAdapter && extra.importAdapter !== 'delimited' ? { mobilePdfPreview: true } : {}),
  read,
  parser,
  edit,
  ...extra,
})
const image = (
  kind: FileKind,
  extensions: readonly string[],
  mime: string,
  visionDirect = false,
): FileCapability => ({
  family: 'image',
  kind,
  extensions,
  open: 'image',
  preview: 'image',
  read: 'image',
  parser: 'image',
  edit: 'none',
  mime,
  visionDirect,
  botAttachment: true,
})
const metadata = (
  family: FileFamily,
  extensions: readonly string[],
  mime?: string,
): FileCapability => ({
  family,
  kind: 'unknown',
  extensions,
  open: 'none',
  preview: 'metadata',
  read: 'none',
  parser: 'none',
  edit: 'none',
  ...(mime ? { mime } : {}),
})

export const FILE_CAPABILITIES: readonly FileCapability[] = [
  editor('word', 'docx', ['docx'], 'docs', 'document', 'office', 'native', {
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    mobileDocument: 'docx',
    mobilePdfPreview: true,
    botAttachment: true,
  }),
  editor('word', 'doc', ['doc'], 'docs', 'text', 'office', 'import', {
    mime: 'application/msword',
    mobileDocument: 'doc',
    targetFormat: 'docx',
    importAdapter: 'word97',
  }),
  editor('word', 'dot', ['dot'], 'docs', 'text', 'office', 'import', {
    targetFormat: 'docx',
    importAdapter: 'word97',
  }),
  editor('word', 'odt', ['odt', 'ott'], 'docs', 'document', 'office', 'import', {
    targetFormat: 'docx',
    importAdapter: 'odf-word',
  }),
  editor('word', 'hwp', ['hwp', 'hwpx'], 'docs', 'document', 'office', 'import', {
    targetFormat: 'docx',
    importAdapter: 'hwp',
  }),
  editor('sheet', 'xlsx', ['xlsx'], 'sheets', 'document', 'office', 'native', {
    mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    mobileDocument: 'xlsx',
    mobilePdfPreview: true,
    botAttachment: true,
  }),
  editor('sheet', 'xlsm', ['xlsm'], 'sheets', 'document', 'office', 'native', {
    mime: 'application/vnd.ms-excel.sheet.macroenabled.12',
    mobilePdfPreview: true,
    botAttachment: true,
  }),
  editor('sheet', 'xls', ['xls'], 'sheets', 'document', 'office', 'import', {
    mime: 'application/vnd.ms-excel',
    mobileDocument: 'xls',
    targetFormat: 'xlsx',
    importAdapter: 'binary-sheet',
  }),
  editor('sheet', 'xlsb', ['xlsb'], 'sheets', 'document', 'office', 'import', {
    mime: 'application/vnd.ms-excel.sheet.binary.macroenabled.12',
    targetFormat: 'xlsx',
    importAdapter: 'binary-sheet',
  }),
  editor('sheet', 'csv', ['csv'], 'sheets', 'text', 'plain', 'import', {
    mime: 'text/csv',
    botAttachment: true,
    targetFormat: 'xlsx',
    importAdapter: 'delimited',
  }),
  editor('sheet', 'tsv', ['tsv'], 'sheets', 'text', 'plain', 'import', {
    mime: 'text/tab-separated-values',
    botAttachment: true,
    targetFormat: 'xlsx',
    importAdapter: 'delimited',
  }),
  editor('sheet', 'ods', ['ods', 'ots'], 'sheets', 'document', 'office', 'import', {
    targetFormat: 'xlsx',
    importAdapter: 'binary-sheet',
  }),
  editor('slides', 'pptx', ['pptx'], 'slides', 'document', 'office', 'native', {
    mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    mobileDocument: 'pptx',
    mobilePdfPreview: true,
    botAttachment: true,
  }),
  editor('slides', 'ppt', ['ppt'], 'slides', 'text', 'office', 'import', {
    mime: 'application/vnd.ms-powerpoint',
    mobileDocument: 'ppt',
    targetFormat: 'pptx',
    importAdapter: 'ppt97',
  }),
  editor('slides', 'odp', ['odp', 'otp'], 'slides', 'document', 'office', 'import', {
    targetFormat: 'pptx',
    importAdapter: 'odf-slides',
  }),
  editor('word', 'wps', ['wps'], 'docs', 'document', 'office', 'import', {
    targetFormat: 'docx',
    importAdapter: 'wps-office',
  }),
  editor('sheet', 'et', ['et'], 'sheets', 'document', 'office', 'import', {
    targetFormat: 'xlsx',
    importAdapter: 'wps-office',
  }),
  editor('slides', 'dps', ['dps'], 'slides', 'document', 'office', 'import', {
    targetFormat: 'pptx',
    importAdapter: 'wps-office',
  }),
  editor('pdf', 'pdf', ['pdf'], 'pdf', 'document', 'office', 'native', {
    mime: 'application/pdf',
    mobileDocument: 'pdf',
    botAttachment: true,
  }),
  editor('text', 'md', ['md', 'markdown'], 'markdown', 'document', 'plain', 'native', {
    mime: 'text/markdown',
    mobilePdfPreview: true,
    botAttachment: true,
  }),
  editor('text', 'txt', ['txt'], 'markdown', 'text', 'plain', 'native', {
    mime: 'text/plain',
    botAttachment: true,
  }),
  editor('text', 'json', ['json'], 'markdown', 'text', 'plain', 'native', {
    mime: 'application/json',
    botAttachment: true,
  }),
  editor('html', 'html', ['html', 'htm'], 'html', 'text', 'plain', 'native', {
    mime: 'text/html',
    mobilePdfPreview: true,
    botAttachment: true,
  }),
  {
    family: 'text',
    kind: 'text',
    extensions: [
      'xml',
      'log',
      'py',
      'js',
      'mjs',
      'cjs',
      'ts',
      'jsx',
      'tsx',
      'css',
      'scss',
      'yaml',
      'yml',
      'toml',
      'ini',
      'conf',
      'cfg',
      'sql',
      'sh',
      'ps1',
      'bat',
      'cmd',
      'java',
      'c',
      'h',
      'cpp',
      'cs',
      'go',
      'rs',
      'rb',
      'php',
      'vue',
      'rst',
    ],
    open: 'none',
    preview: 'text',
    read: 'text',
    parser: 'plain',
    edit: 'none',
    mime: 'text/plain',
    botAttachment: true,
  },
  image('png', ['png'], 'image/png', true),
  image('jpg', ['jpg'], 'image/jpeg', true),
  image('jpeg', ['jpeg'], 'image/jpeg', true),
  image('webp', ['webp'], 'image/webp', true),
  image('gif', ['gif'], 'image/gif', true),
  image('bmp', ['bmp'], 'image/bmp'),
  image('svg', ['svg'], 'image/svg+xml'),
  image('avif', ['avif'], 'image/avif'),
  image('ico', ['ico'], 'image/x-icon'),
  metadata('image', ['tif', 'tiff', 'heic', 'heif', 'psd', 'raw', 'dng']),
  metadata('audio', ['mp3', 'wav', 'flac', 'm4a', 'aac', 'ogg']),
  metadata('video', ['mp4', 'mov', 'mkv', 'webm', 'avi']),
  metadata('archive', ['zip', 'rar', '7z', 'tar', 'gz', 'xz']),
]
const byExtension = new Map<string, FileCapability>(
  FILE_CAPABILITIES.flatMap((cap) => cap.extensions.map((ext) => [ext, cap])),
)
const fallback: FileCapability = Object.freeze({
  family: 'other',
  kind: 'unknown',
  extensions: [],
  open: 'none',
  preview: 'metadata',
  read: 'none',
  parser: 'none',
  edit: 'none',
})
export function fileExtension(name: string) {
  const leaf = name.split(/[\\/]/u).pop() ?? ''
  const dot = leaf.lastIndexOf('.')
  return dot > 0 ? leaf.slice(dot + 1).toLowerCase() : ''
}
export function capabilityForExtension(extension: string): FileCapability {
  return byExtension.get(extension.replace(/^\./, '').toLowerCase()) ?? fallback
}
export function fileCapability(name: string): FileCapability {
  return capabilityForExtension(fileExtension(name))
}
export type FileCapabilityInfo = Pick<
  FileCapability,
  'family' | 'open' | 'preview' | 'read' | 'edit' | 'mime' | 'targetFormat' | 'importAdapter'
>
export function fileCapabilityInfo(name: string): FileCapabilityInfo {
  const { family, open, preview, read, edit, mime, targetFormat, importAdapter } =
    fileCapability(name)
  return {
    family,
    open,
    preview,
    read,
    edit,
    ...(mime ? { mime } : {}),
    ...(targetFormat ? { targetFormat } : {}),
    ...(importAdapter ? { importAdapter } : {}),
  }
}
export const EDITOR_FILE_EXTENSIONS = FILE_CAPABILITIES.flatMap((cap) =>
  cap.open !== 'none' && cap.open !== 'image' ? [...cap.extensions] : [],
)
export const IMAGE_FILE_EXTENSIONS = FILE_CAPABILITIES.flatMap((cap) =>
  cap.open === 'image' ? [...cap.extensions] : [],
)
export const OPENABLE_FILE_EXTENSIONS = [...EDITOR_FILE_EXTENSIONS, ...IMAGE_FILE_EXTENSIONS]
export const DIRECT_VISION_MIMES = [
  ...new Set(FILE_CAPABILITIES.filter((cap) => cap.visionDirect).map((cap) => cap.mime!)),
]
export const PLAIN_TEXT_EXTENSIONS = FILE_CAPABILITIES.flatMap((cap) =>
  cap.parser === 'plain' ? [...cap.extensions] : [],
)
export const READABLE_ATTACHMENT_EXTENSIONS = FILE_CAPABILITIES.flatMap((cap) =>
  cap.read === 'document' || cap.read === 'text' ? [...cap.extensions] : [],
)
export function extensionsForFamily(family: FileFamily) {
  return FILE_CAPABILITIES.filter((cap) => cap.family === family).flatMap((cap) => cap.extensions)
}
export function extensionsForEditor(editor: FileEditor): string[] {
  return FILE_CAPABILITIES.filter((cap) => cap.open === editor).flatMap((cap) => cap.extensions)
}
export const FILE_FILTER_GROUPS: Readonly<Record<string, readonly string[]>> = {
  docx: extensionsForFamily('word'),
  xlsx: extensionsForFamily('sheet'),
  pptx: extensionsForFamily('slides'),
  pdf: extensionsForFamily('pdf'),
  md: extensionsForFamily('text'),
  html: extensionsForFamily('html'),
  image: extensionsForFamily('image'),
}
export function matchesFileCapability(name: string, filter: string): boolean {
  const raw = filter.trim().replace(/^\./, '').toLowerCase()
  const extension = fileExtension(name)
  const cap = fileCapability(name)
  if (raw === extension) return true
  if (raw === cap.family || raw === cap.kind) return true
  if (raw === 'images') return cap.family === 'image'
  if (raw === 'readable') return cap.read !== 'none'
  if (raw === 'openable') return cap.open !== 'none'
  return false
}
export function fileCapabilityLabel(
  cap: Pick<FileCapability, 'preview' | 'open' | 'read' | 'edit'>,
  zh = true,
) {
  if (zh)
    return `可查看${cap.preview === 'metadata' ? '文件信息' : '内容'} · ${cap.open === 'none' ? '不支持直接打开' : '可打开'} · ${cap.read === 'none' ? 'Agent 不可读' : 'Agent 可读'} · ${cap.edit === 'native' ? '可编辑' : cap.edit === 'import' ? '导入后编辑' : '只读'}`
  return `${cap.preview === 'metadata' ? 'File info' : 'Content preview'} · ${cap.open === 'none' ? 'No native open' : 'Openable'} · ${cap.read === 'none' ? 'Not agent-readable' : 'Agent-readable'} · ${cap.edit === 'native' ? 'Editable' : cap.edit === 'import' ? 'Edit after import' : 'Read-only'}`
}
export function mobileDocumentType(name: string, mime?: string) {
  const normalized = mime?.split(';')[0]?.trim().toLowerCase()
  const fromMime = normalized
    ? FILE_CAPABILITIES.find((cap) => cap.mobileDocument && cap.mime === normalized)
    : undefined
  return fromMime?.mobileDocument ?? fileCapability(name).mobileDocument ?? null
}

/** Byte validation and any required conversion happen on the authenticated desktop. */
export function acceptsMobileAttachment(name: string) {
  const cap = fileCapability(name)
  return !!cap.botAttachment || !!cap.importAdapter
}

export { isWpsFormat, WPS_INTERCHANGE, wpsTargets, type WpsFormat } from './wps-formats'

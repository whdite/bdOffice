import type { DocumentTabKind } from '../shared/tabs-api'
import {
  FILE_CAPABILITIES,
  fileCapability,
  fileExtension,
  type FileEditor,
} from '@genoffice/file-parse/file-types'

// shared by the open route, the open-dialog filter and the rename gate so they cannot drift
// .odt/.odp (and the .ott/.ots/.otp templates), legacy Word .doc/.dot, PowerPoint .ppt
// and .hwp/.hwpx open through the docs/slides/sheets import filters (converted copies)
const editorRegex = (kind: FileEditor) =>
  new RegExp(
    `\\.(${FILE_CAPABILITIES.filter((cap) => cap.open === kind)
      .flatMap((cap) => cap.extensions)
      .join('|')})$`,
    'i',
  )
const DOCX_RE = editorRegex('docs')
const XLSX_RE = editorRegex('sheets')
const PPTX_RE = editorRegex('slides')
const PDF_RE = editorRegex('pdf')
const HTML_RE = editorRegex('html')
const TEXT_RE = editorRegex('markdown')

export { DOCX_RE, XLSX_RE, PPTX_RE, PDF_RE, HTML_RE, TEXT_RE }

export function appForPath(path: string): DocumentTabKind | undefined {
  const open = fileCapability(path).open
  return open === 'none' || open === 'image' ? undefined : open
}

/** A legal name in an extension no app routes to would turn an openable file into an unopenable one. */
export function renameStaysInApp(from: string, newName: string): boolean {
  const source = fileCapability(from)
  const target = fileCapability(newName)
  if (fileExtension(from) === fileExtension(newName)) return true
  if (source.open === 'image')
    return (
      (source.kind === 'jpg' || source.kind === 'jpeg') &&
      (target.kind === 'jpg' || target.kind === 'jpeg')
    )
  // An extension change within one editor is not necessarily a file conversion.
  if (['word', 'sheet', 'slides'].includes(source.family)) return false
  const current = appForPath(from)
  if (!current) return true
  return appForPath(newName) === current
}

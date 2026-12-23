import JSZip from 'jszip'
import { hasOle2Signature, openOle2Container } from '@genoffice/compound-file'
import { assertZipInflatesWithinLimits } from '@genoffice/docx-engine'
import type { NativeImportFormat } from './file-types'

const parts = { docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' }
const streams = {
  docx: ['WordDocument'],
  xlsx: ['Workbook', 'Book'],
  pptx: ['PowerPoint Document'],
}
const unsupported = () =>
  new Error('无法识别该文件的内部格式。请用 WPS 将原件另存为 DOCX、XLSX 或 PPTX 后重试。')
const locked = () =>
  new Error('文件受密码保护或包含活动内容。请在 WPS 中确认后另存为无宏、未加密副本。')

/** Kingsoft extensions can carry OOXML or legacy compound files. Verify the
 * declared document family before selecting a reader. Do not launch Office. */
export async function inspectWps(
  input: Uint8Array,
  format: NativeImportFormat,
): Promise<'ooxml' | 'binary'> {
  if (hasOle2Signature(input)) {
    const opened = openOle2Container(input, {
      maxBytes: 512 * 1024 * 1024,
      maxStreamBytes: 256 * 1024 * 1024,
    })
    if (!opened.ok) throw unsupported()
    const names = opened.container.streams()
    if (
      names.some((name) =>
        /^(EncryptedPackage|EncryptionInfo|VBA|Macros|_VBA_PROJECT_CUR)$/i.test(name),
      )
    )
      throw locked()
    if (!streams[format].some((name) => opened.container.stream(name)?.byteLength))
      throw unsupported()
    return 'binary'
  }
  if (input[0] !== 0x50 || input[1] !== 0x4b) throw unsupported()
  await assertZipInflatesWithinLimits(input)
  const zip = await JSZip.loadAsync(input)
  const types = await zip.file('[Content_Types].xml')?.async('string')
  if (
    !types ||
    !zip.file(parts[format]) ||
    !zip.file('_rels/.rels') ||
    Object.values(parts).some((key) => key !== parts[format] && zip.file(key))
  )
    throw unsupported()
  if (
    /macroEnabled|vbaProject|activeX|macroSheet/i.test(types) ||
    Object.keys(zip.files).some((x) => /vbaProject\.bin$|\/activeX\//i.test(x))
  )
    throw locked()
  const kind = {
    docx: 'wordprocessingml.document',
    xlsx: 'spreadsheetml.sheet',
    pptx: 'presentationml.presentation',
  }[format]
  if (!types.includes(kind + '.main+xml')) throw unsupported()
  return 'ooxml'
}

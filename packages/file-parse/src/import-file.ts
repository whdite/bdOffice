import { mkdtemp, readFile, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileCapability, fileExtension, type NativeImportFormat } from './file-types'
import { decodeCsvBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import'
import { csvToXlsxBufferForOpen } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'

export const MAX_OFFICE_IMPORT_BYTES = 512 * 1024 * 1024
const LOSSY_WORKBOOK_NOTICE =
  'Legacy workbook conversion preserves supported values, formulas and cell data; unsupported charts or other features may not carry over.'
export type WorkbookImportConverter = (source: string, target: string) => Promise<unknown>
let workbookConverter: WorkbookImportConverter | undefined
let preferredDelimitedEncoding: (() => string | undefined) | undefined

/** The host supplies its existing native workbook backend, never a shell command. */
export function configureWorkbookImportConverter(
  converter: WorkbookImportConverter | undefined,
  preferredEncoding?: () => string | undefined,
): void {
  workbookConverter = converter
  preferredDelimitedEncoding = preferredEncoding
}

export const importDelimitedEncoding = () => preferredDelimitedEncoding?.()

export interface OfficeImportResult {
  format: NativeImportFormat
  bytes: Uint8Array
  warnings: string[]
}

/** Convert an authorized existing file without modifying it or publishing a destination.
 * Callers own the working-copy lifetime and final-save authorization. */
export async function convertOfficeImport(
  source: string,
  options: {
    workbook?: WorkbookImportConverter
    preferredEncoding?: string
    signal?: AbortSignal
  } = {},
): Promise<OfficeImportResult> {
  const cap = fileCapability(source)
  if (!cap.importAdapter || !cap.targetFormat)
    throw new Error('No import adapter for this file format.')
  const info = await stat(source)
  if (!info.isFile() || info.size > MAX_OFFICE_IMPORT_BYTES)
    throw new Error('Office import input is not a regular file or exceeds the 512 MB limit.')
  options.signal?.throwIfAborted()
  let bytes: Uint8Array
  let warnings: string[] = []
  if (cap.importAdapter === 'binary-sheet') {
    const converter = options.workbook ?? workbookConverter
    if (!converter) throw new Error('The native workbook import backend is unavailable.')
    const directory = await mkdtemp(join(tmpdir(), 'bigdogoffice-file-import-'))
    try {
      const target = join(directory, 'converted.xlsx')
      await converter(source, target)
      options.signal?.throwIfAborted()
      const output = await stat(target)
      if (!output.isFile() || output.size <= 0 || output.size > MAX_OFFICE_IMPORT_BYTES)
        throw new Error('Invalid converted workbook size.')
      bytes = await readFile(target)
      warnings = [LOSSY_WORKBOOK_NOTICE]
    } finally {
      await rm(directory, { recursive: true, force: true })
    }
  } else {
    const input = await readFile(source)
    switch (cap.importAdapter) {
      case 'delimited': {
        const result = await csvToXlsxBufferForOpen(
          decodeCsvBuffer(input, options.preferredEncoding ?? importDelimitedEncoding()),
          'Sheet1',
          fileExtension(source) === 'tsv' ? '\t' : undefined,
          options.signal ? { signal: options.signal } : undefined,
        )
        bytes = result.buffer
        break
      }
      case 'word97': {
        const result = await (await import('@genoffice/doc2docx')).convertLegacyDocToDocx(input)
        bytes = result.docx
        warnings = result.warnings
        break
      }
      case 'odf-word': {
        const result = await (await import('@genoffice/odf2ooxml')).convertOdtToDocx(input)
        bytes = result.docx
        warnings = result.dropped ? [`Unsupported ODF elements: ${result.dropped}`] : []
        break
      }
      case 'hwp': {
        const result = await (await import('@genoffice/hwp2docx')).convertHwpToDocx(input)
        bytes = result.docx
        warnings = result.dropped ? [`Unsupported HWP elements: ${result.dropped}`] : []
        break
      }
      case 'ppt97': {
        const result = await (await import('@genoffice/ppt2pptx')).convertPptToPptx(input)
        bytes = result.bytes
        warnings = result.warnings
        break
      }
      case 'odf-slides': {
        const result = await (await import('@genoffice/odf2ooxml')).convertOdpToPptx(input)
        bytes = result.pptx
        warnings = result.dropped ? [`Unsupported ODF elements: ${result.dropped}`] : []
        break
      }
    }
  }
  options.signal?.throwIfAborted()
  if (!bytes?.byteLength || bytes.byteLength > MAX_OFFICE_IMPORT_BYTES)
    throw new Error('Invalid Office import output size.')
  return { format: cap.targetFormat, bytes, warnings }
}

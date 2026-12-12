import iconv from 'iconv-lite'
import {
  csvRows,
  decodeDelimitedBuffer,
  resolveImportDelimiter,
  splitSepDeclaration,
} from './csv-import'

export interface DelimitedSaveOptions {
  extension: 'csv' | 'tsv'
  preferredEncoding?: string
  /** A structural edit may change which source field occupies a coordinate. */
  preserveCoordinates: boolean
  changed: (row: number, column: number) => boolean
  maxChars: number
}

function recordEnding(text: string): string {
  let quoted = false
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '"') {
      if (quoted && text[i + 1] === '"') i++
      else quoted = !quoted
    } else if (!quoted && ch === '\r') {
      return text[i + 1] === '\n' ? '\r\n' : '\r'
    } else if (!quoted && ch === '\n') return '\n'
  }
  return '\r\n'
}

function quoteField(value: string, delimiter: string, force = false): string {
  return force || value.includes(delimiter) || /["\r\n]/.test(value)
    ? `"${value.replaceAll('"', '""')}"`
    : value
}

/** Write the original encoding, delimiter and record endings. Untouched cells retain their
 * lexical values (e.g. 12.50, long IDs and embedded CRLF), even if the workbook paints them
 * differently. Never silently substitute unrepresentable characters in a legacy encoding. */
export function rewriteDelimitedSource(
  original: Uint8Array | undefined,
  canonicalCsv: string,
  options: DelimitedSaveOptions,
): Buffer {
  const source =
    original === undefined
      ? { text: '', encoding: 'utf-8', bom: true }
      : decodeDelimitedBuffer(original, options.preferredEncoding)
  const delimiter = options.extension === 'tsv' ? '\t' : resolveImportDelimiter(source.text)
  const ending = recordEnding(source.text)
  const hasFinalEnding = source.text.length === 0 || /[\r\n]$/.test(source.text)
  const declared = splitSepDeclaration(source.text).delimiter !== undefined
  const oldRows = csvRows(source.text, delimiter, {
    preserveFieldLineEndings: true,
    preserveTrailingRows: true,
  })
  const currentRows = csvRows(canonicalCsv, ',', {
    literal: true,
    preserveFieldLineEndings: true,
    preserveTrailingRows: true,
  })
  const output: string[] = []
  let length = 0
  const append = (line: string) => {
    length += line.length
    if (length > options.maxChars) throw new Error('Delimited export exceeds the save limit.')
    output.push(line)
  }
  if (declared) append(`sep=${delimiter}${ending}`)
  let rowIndex = 0
  for (;;) {
    const current = currentRows.next()
    const previous = options.preserveCoordinates
      ? oldRows.next()
      : { done: true as const, value: undefined }
    if (current.done && previous.done) break
    const before = previous.value ?? []
    const after = current.value ?? []
    const row: string[] = []
    const width = Math.max(before.length, after.length)
    for (let column = 0; column < width; column++) {
      const changed = options.changed(rowIndex, column)
      if (!changed && column < before.length) row.push(before[column]!)
      else row.push(after[column] ?? '')
    }
    // The workbook represents a rectangle; do not manufacture trailing empty fields in a
    // ragged source just because a different row owns the widest column.
    if (options.preserveCoordinates) {
      while (
        row.length > before.length &&
        row.at(-1) === '' &&
        !options.changed(rowIndex, row.length - 1)
      )
        row.pop()
    }
    if (rowIndex > 0) append(ending)
    append(
      row
        .map((v) =>
          quoteField(
            v,
            delimiter,
            !declared && rowIndex === 0 && row.length === 1 && /^sep=.$/i.test(v),
          ),
        )
        .join(delimiter),
    )
    rowIndex++
  }
  if (rowIndex && hasFinalEnding) append(ending)
  const text = output.join('')
  if (!iconv.encodingExists(source.encoding))
    throw new Error(`Unsupported source encoding: ${source.encoding}`)
  const body = iconv.encode(text, source.encoding, { addBOM: false })
  if (iconv.decode(body, source.encoding, { stripBOM: false }) !== text) {
    throw new Error(
      `The edited value cannot be represented in ${source.encoding}. Save a new XLSX or UTF-8 delimited file instead.`,
    )
  }
  const bom = source.bom
    ? source.encoding === 'utf-16le'
      ? Buffer.from([0xff, 0xfe])
      : source.encoding === 'utf-16be'
        ? Buffer.from([0xfe, 0xff])
        : Buffer.from([0xef, 0xbb, 0xbf])
    : Buffer.alloc(0)
  return Buffer.concat([bom, body])
}

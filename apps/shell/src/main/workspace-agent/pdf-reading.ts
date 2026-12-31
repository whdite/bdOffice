import {
  parseFileToText as parse,
  pdfPagesToText as pages,
  pdfTextWindow as windowOfPages,
} from '@genoffice/file-parse'
import { readPdfText } from '../../../../pdf/src/main/read-text'

async function recover(bytes: Uint8Array, missing: number[]) {
  const secondary = await readPdfText(bytes, { pages: missing })
  return new Map(secondary.pages.map((page) => [page.page, page.text]))
}

export function pdfPagesToText(bytes: Uint8Array, selected?: readonly number[]) {
  return pages(bytes, selected, recover)
}

export function pdfTextWindow(bytes: Uint8Array, limit: number) {
  return windowOfPages(bytes, limit, recover)
}

export function parseFileToText(path: string, options?: Parameters<typeof parse>[1]) {
  return parse(path, { ...options, pdfFallback: recover })
}

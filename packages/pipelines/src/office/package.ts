import JSZip from 'jszip'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import { assertZipInflatesWithinLimits } from '@genoffice/zip-gate'
import { createHash } from 'node:crypto'
import type { Plan, Family } from '@genoffice/agent-core/office-workflows'

export type { Plan, Family }
export interface Input {
  name: string
  data: Uint8Array
}
export interface Result {
  name: string
  data: Uint8Array
  note: string
  preview?: string[][]
}
export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
export const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
export const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const parts = {
  docx: 'word/document.xml',
  xlsx: 'xl/workbook.xml',
  pptx: 'ppt/presentation.xml',
}
export const stem = (path: string) => path.replace(/\.[^.]+$/, '')
export const digest = (bytes: Uint8Array | string) =>
  createHash('sha256').update(bytes).digest('hex')
export const escape = (s: string) =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
export function xml(s: string) {
  if (!s || s.length > 64 * 1024 * 1024 || /<!DOCTYPE|<!ENTITY/i.test(s))
    throw Error('缺少必要的 XML 部件或部件超限')
  let malformed = false
  const bad = () => {
    malformed = true
  }
  const d = new DOMParser({
    errorHandler: { warning: bad, error: bad, fatalError: bad },
  }).parseFromString(s, 'application/xml')
  if (malformed || !d.documentElement || d.documentElement.localName === 'parsererror')
    throw Error('文件结构无效，请在原应用中检查后另存')
  return d
}
export const serialize = (node: Node) => new XMLSerializer().serializeToString(node)
export function tags(root: Document | Element, ns: string, name: string) {
  return Array.from(root.getElementsByTagNameNS(ns, name))
}
export function children(el: Element, ns: string, name?: string) {
  return Array.from(el.childNodes).filter(
    (n): n is Element =>
      n.nodeType === 1 &&
      (n as Element).namespaceURI === ns &&
      (!name || (n as Element).localName === name),
  )
}
export function child(el: Element | undefined, ns: string, key: string) {
  return el ? children(el, ns, key)[0] : undefined
}
export async function part(zip: JSZip, name: string) {
  return xml((await zip.file(name)?.async('string')) || '')
}
export async function openPackage(data: Uint8Array, family: Family) {
  await assertZipInflatesWithinLimits(data, {
    maxParts: 10000,
    maxPartBytes: 96 * 1024 * 1024,
    maxTotalBytes: 384 * 1024 * 1024,
  })
  const zip = await JSZip.loadAsync(data, { createFolders: false })
  const manifest = await zip.file('[Content_Types].xml')?.async('string')
  if (!manifest || !zip.file(parts[family]) || !zip.file('_rels/.rels'))
    throw Error('实际文件结构与所选格式不符')
  if (
    /vbaProject|macroEnabled|macroSheet|xmlsignature/i.test(manifest) ||
    Object.keys(zip.files).some((k) =>
      /(^|\/)(_xmlsignatures|activeX|macrosheets)(\/|$)|vbaProject\.bin$/i.test(k),
    )
  )
    throw Error('含宏、签名或活动控件。请提供无宏、未签名的工作副本。')
  return zip
}
export async function packed(z: JSZip) {
  return z.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 4 },
    streamFiles: false,
  })
}
export async function instantiate(source: Input, family: Family): Promise<Result> {
  const z = await openPackage(source.data, family)
  const name = '[Content_Types].xml'
  const types = await z.file(name)!.async('string')
  const normal = types
    .replace('wordprocessingml.template.main+xml', 'wordprocessingml.document.main+xml')
    .replace('presentationml.template.main+xml', 'presentationml.presentation.main+xml')
    .replace('spreadsheetml.template.main+xml', 'spreadsheetml.sheet.main+xml')
  if (normal !== types) z.file(name, normal)
  const data = normal !== types ? await packed(z) : source.data
  const doc = await part(await openPackage(data, family), parts[family])
  const info =
    family === 'xlsx'
      ? tags(doc, X, 'sheet')
          .map((el) => el.getAttribute('name') || '')
          .slice(0, 10)
          .join(' / ')
      : family === 'pptx'
        ? tags(doc, P, 'sldId').length + ' 页'
        : tags(doc, W, 't')
            .map((n) => n.textContent)
            .join(' ')
            .slice(0, 160)
  return {
    data,
    name: stem(source.name) + '-副本.' + family,
    note: '已校验模板，生成独立副本',
    preview: [['模板内容'], [info]],
  }
}

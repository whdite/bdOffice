import { XMLParser, XMLValidator } from 'fast-xml-parser'
import { fileCapability } from './file-types'

export interface ImageFileInfo {
  mime: string
  width?: number
  height?: number
  direct: boolean
}
const svgTags = new Set([
  'svg',
  'g',
  'defs',
  'title',
  'desc',
  'metadata',
  'path',
  'rect',
  'circle',
  'ellipse',
  'line',
  'polyline',
  'polygon',
  'text',
  'tspan',
  'textPath',
  'linearGradient',
  'radialGradient',
  'stop',
  'clipPath',
  'mask',
  'pattern',
  'marker',
  'symbol',
  'use',
  'filter',
  'feGaussianBlur',
  'feOffset',
  'feBlend',
  'feColorMatrix',
  'feComposite',
  'feFlood',
  'feMerge',
  'feMergeNode',
  'feDropShadow',
])
/** A local SVG is untrusted data, not an HTML page. Accept static drawings
 * only; no external assets, script, navigation, entities or foreign HTML. The
 * renderer additionally uses an inert <img> under a network-free CSP. */
export function isStaticSvg(bytes: Uint8Array): boolean {
  if (bytes.length > 2 * 1024 * 1024) return false
  try {
    const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
    if (
      /<!DOCTYPE|<!ENTITY|<\?xml-stylesheet/i.test(source) ||
      XMLValidator.validate(source) !== true
    )
      return false
    const nodes = new XMLParser({
      preserveOrder: true,
      ignoreAttributes: false,
      attributeNamePrefix: '',
      processEntities: false,
      ignoreDeclaration: true,
      ignorePiTags: true,
      trimValues: false,
    }).parse(source) as unknown
    if (!Array.isArray(nodes)) return false
    let count = 0,
      hasRoot = false
    const visit = (items: unknown[], depth: number): boolean => {
      if (depth > 80) return false
      for (const raw of items) {
        if (!raw || typeof raw !== 'object') return false
        const node = raw as Record<string, unknown>
        for (const [tag, value] of Object.entries(node)) {
          if (tag === ':@' || tag === '#text' || tag === '#comment' || tag === '?xml') continue
          const name = tag.split(':').pop()!
          if (!svgTags.has(name) || ++count > 50000) return false
          if (depth === 0) {
            if (name !== 'svg' || hasRoot) return false
            hasRoot = true
          }
          const attrs = node[':@']
          if (attrs && typeof attrs === 'object')
            for (const [key, val] of Object.entries(attrs)) {
              const field = key.toLowerCase().split(':').pop()!
              const text = String(val)
              if (
                field.startsWith('on') ||
                field === 'src' ||
                field === 'base' ||
                field === 'target'
              )
                return false
              if (key === 'xmlns' || key.startsWith('xmlns:')) continue
              if (field === 'href' && !/^#[\w.:-]+$/.test(text)) return false
              if (/javascript:|vbscript:|file:|https?:|data:|@import|expression\s*\(/i.test(text))
                return false
              for (const match of text.matchAll(/url\s*\(([^)]*)\)/gi))
                if (!/^\s*['"]?#[\w.:-]+['"]?\s*$/.test(match[1] ?? '')) return false
            }
          if (Array.isArray(value) && !visit(value, depth + 1)) return false
        }
      }
      return true
    }
    return visit(nodes, 0) && hasRoot
  } catch {
    return false
  }
}
const prefix = (b: Uint8Array, values: number[], offset = 0) =>
  values.every((v, i) => b[offset + i] === v)
const ascii = (b: Uint8Array, start: number, end: number) =>
  String.fromCharCode(...b.subarray(start, end))
/** Validate the declared image format before sending/displaying its bytes. */
export function inspectImageFile(name: string, b: Uint8Array): ImageFileInfo | null {
  const cap = fileCapability(name),
    mime = cap.mime
  if (cap.read !== 'image' || !mime || b.length < 6) return null
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
  let width: number | undefined,
    height: number | undefined,
    valid = false
  if (mime === 'image/png') {
    valid =
      b.length >= 24 && prefix(b, [137, 80, 78, 71, 13, 10, 26, 10]) && ascii(b, 12, 16) === 'IHDR'
    if (valid) {
      width = view.getUint32(16)
      height = view.getUint32(20)
    }
  } else if (mime === 'image/jpeg') {
    valid = prefix(b, [255, 216, 255])
    if (valid) {
      let i = 2
      while (i + 9 < b.length) {
        if (b[i] !== 255) break
        while (b[i] === 255) i++
        const marker = b[i++]!
        if (marker === 0xda || marker === 0xd9) break
        if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue
        if (i + 2 > b.length) break
        const size = view.getUint16(i)
        if (size < 2 || i + size > b.length) break
        if (
          [0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf].includes(
            marker,
          ) &&
          size >= 7
        ) {
          height = view.getUint16(i + 3)
          width = view.getUint16(i + 5)
          break
        }
        i += size
      }
    }
  } else if (mime === 'image/gif') {
    valid = b.length >= 13 && ['GIF87a', 'GIF89a'].includes(ascii(b, 0, 6))
    if (valid) {
      width = view.getUint16(6, true)
      height = view.getUint16(8, true)
    }
  } else if (mime === 'image/webp') {
    valid = b.length >= 16 && ascii(b, 0, 4) === 'RIFF' && ascii(b, 8, 12) === 'WEBP'
  } else if (mime === 'image/bmp') {
    valid = b.length >= 26 && ascii(b, 0, 2) === 'BM'
    if (valid) {
      width = Math.abs(view.getInt32(18, true))
      height = Math.abs(view.getInt32(22, true))
    }
  } else if (mime === 'image/x-icon') {
    valid = b.length >= 22 && prefix(b, [0, 0, 1, 0]) && view.getUint16(4, true) > 0
    width = b[6] || 256
    height = b[7] || 256
  } else if (mime === 'image/avif') {
    valid =
      b.length >= 16 &&
      ascii(b, 4, 8) === 'ftyp' &&
      /avif|avis/.test(ascii(b, 8, Math.min(b.length, 64)))
  } else if (mime === 'image/svg+xml') valid = isStaticSvg(b)
  if (!valid || (width !== undefined && width <= 0) || (height !== undefined && height <= 0))
    return null
  // Bound decoded pixel counts before offering the file to a rasterizer.
  if (width && height && (width > 32768 || height > 32768 || width * height > 100_000_000))
    return null
  return { mime, width, height, direct: cap.visionDirect === true }
}

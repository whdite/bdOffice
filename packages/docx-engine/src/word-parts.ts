import type JSZip from 'jszip'
import { needsOoxmlNormalization, normalizeOoxmlXml } from './ooxml-normalize'
import { attrsOf, findChild, findChildren, nameOf, xmlParser, type XNode } from './xml-utils'
import type { RelInfo } from './parse-xml-text'

const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/'
const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function isType(rel: RelInfo, kind: string): boolean {
  return rel.type === OFFICE + kind || rel.type === STRICT + kind
}

// Keep nearby targets relative and root cross-folder targets at the package.
export function partTarget(owner: string, part: string): string {
  const folder = owner.slice(0, owner.lastIndexOf('/') + 1)
  const target = part.startsWith(folder) ? part.slice(folder.length) : '/' + part
  return target.split('/').map(encodeURIComponent).join('/')
}

export function relationshipPart(owner: string): string {
  return owner.replace(/([^/]+)$/, '_rels/$1.rels')
}

/** The relationship graph wins over names. Tolerate a loose main document
 * only in old packages with no officeDocument relationship at all. */
export async function resolveMainDocumentPath(zip: JSZip): Promise<string | null> {
  const rels = await parseRels(zip, '_rels/.rels')
  for (const rel of rels.values()) {
    if (!isType(rel, 'officeDocument')) continue
    const path =
      rel.targetMode?.toLowerCase() === 'external'
        ? null
        : resolveRelationshipTargetPath('', rel.target)
    return path && zip.file(path) ? path : null
  }
  return zip.file('word/document.xml') ? 'word/document.xml' : null
}

export function resolveRelationshipTargetPath(sourcePath: string, target: string): string | null {
  const withoutFragment = target.split('#', 1)[0]
  if (!withoutFragment || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(withoutFragment)) return null
  let decoded: string
  try {
    decoded = decodeURIComponent(withoutFragment)
  } catch {
    return null
  }
  const sourceSlash = sourcePath.lastIndexOf('/')
  const base = sourceSlash >= 0 ? sourcePath.slice(0, sourceSlash + 1) : ''
  // Test the root anchor after normalizing: a backslash-led target is rooted too.
  const normalized = decoded.replace(/\\/g, '/')
  if (
    normalized.startsWith('//') ||
    /^[A-Za-z][\w+.-]*:/.test(normalized) ||
    /[\x00-\x1f]/.test(normalized)
  )
    return null
  const path = normalized.startsWith('/') ? normalized.slice(1) : `${base}${normalized}`
  const parts: string[] = []
  for (const segment of path.split('/')) {
    if (!segment || segment === '.') continue
    if (segment === '..') {
      if (parts.length === 0) return null
      parts.pop()
    } else {
      parts.push(segment)
    }
  }
  return parts.join('/') || null
}

export async function parseRels(zip: JSZip, path: string): Promise<Map<string, RelInfo>> {
  const rels = new Map<string, RelInfo>()
  const file = zip.file(path)
  if (!file) return rels
  // fast-xml-parser rejects a DOCTYPE declaring external entities; drop the
  // prologue instead of failing the whole document (entities never resolve —
  // XXE-safe — and Relationship elements carry everything in attributes)
  const relsXml = (await file.async('string')).replace(
    /<!DOCTYPE(?:[^>"'\x5B\x5D]|\[[\s\S]*?\]|"[^"]*"|'[^']*')*>/i,
    '',
  )
  const parsed = xmlParser.parse(
    needsOoxmlNormalization(relsXml) ? normalizeOoxmlXml(relsXml) : relsXml,
  ) as XNode[]
  const root = parsed.find((n) => nameOf(n) === 'Relationships')
  if (!root) return rels
  const xmlns = attrsOf(root).xmlns
  if (xmlns && xmlns !== 'http://schemas.openxmlformats.org/package/2006/relationships') return rels
  for (const relNode of findChildren(root, 'Relationship')) {
    const attrs = attrsOf(relNode)
    if (!attrs['Id']) continue
    rels.set(attrs['Id'], {
      target: attrs['Target'] ?? '',
      type: attrs['Type'] ?? '',
      targetMode: attrs['TargetMode'],
    })
  }
  return rels
}

const conventional = {
  settings: 'settings.xml',
  styles: 'styles.xml',
  numbering: 'numbering.xml',
  theme: 'theme/theme1.xml',
  fontTable: 'fontTable.xml',
  comments: 'comments.xml',
  footnotes: 'footnotes.xml',
  endnotes: 'endnotes.xml',
} as const
type Kind = keyof typeof conventional
interface Part {
  path: string
  linked: boolean
  target: string
}
const graph = new WeakMap<JSZip, Promise<{ owner: string; rels: Map<string, RelInfo> }>>()

/** Parse and save use separate ZIP instances. The source graph is immutable
 * for the duration of each operation. Never dereference an external target. */
export function documentGraph(zip: JSZip) {
  let entry = graph.get(zip)
  if (!entry) {
    entry = (async () => {
      const owner = (await resolveMainDocumentPath(zip)) ?? 'word/document.xml'
      return { owner, rels: await parseRels(zip, relationshipPart(owner)) }
    })()
    graph.set(zip, entry)
  }
  return entry
}

export async function wordPart(zip: JSZip, kind: Kind): Promise<Part> {
  const { owner, rels } = await documentGraph(zip)
  for (const rel of rels.values()) {
    if (!isType(rel, kind) || rel.targetMode?.toLowerCase() === 'external') continue
    const path = resolveRelationshipTargetPath(owner, rel.target)
    if (path && path !== owner && !path.endsWith('.rels') && path !== '[Content_Types].xml')
      return { path, linked: true, target: rel.target }
  }
  const target = conventional[kind]
  const local = resolveRelationshipTargetPath(owner, target)!
  const path = zip.file(local) ? local : 'word/' + target
  // A stray settings.xml must not silently switch compatibility, tracking or
  // layout. Keep the loose legacy fallback for media/style-only test packages.
  if (kind === 'settings' && zip.file(local) && zip.file(owner)) {
    let i = 1
    while (zip.file(resolveRelationshipTargetPath(owner, `settings${i}.xml`)!)) i++
    const fresh = `settings${i}.xml`
    return { path: resolveRelationshipTargetPath(owner, fresh)!, target: fresh, linked: false }
  }
  if (kind === 'settings' || !zip.file(path)) return { path: local, target, linked: false }
  return { path, linked: false, target }
}

interface SettingsView {
  xml: string
  root?: XNode
}
const settingsCache = new WeakMap<JSZip, Promise<SettingsView>>()
/** Normalize a read view only. Editing text must not rename the settings
 * part, change its prefixes or strip vendor-specific options. */
function settingsView(zip: JSZip): Promise<SettingsView> {
  let view = settingsCache.get(zip)
  if (!view) {
    view = (async (): Promise<SettingsView> => {
      const part = await wordPart(zip, 'settings')
      const raw = await zip.file(part.path)?.async('string')
      if (!raw) return { xml: '' }
      const xml =
        needsOoxmlNormalization(raw) || /=\s*'|\s=\s*"/.test(raw) ? normalizeOoxmlXml(raw) : raw
      try {
        const root = (xmlParser.parse(xml) as XNode[]).find((n) => nameOf(n) === 'w:settings')
        if (root && attrsOf(root)['xmlns:w'] === WORD) return { root, xml }
      } catch {
        // An invalid optional part must not prevent opening the document.
      }
      return { xml: '' }
    })()
    settingsCache.set(zip, view)
  }
  return view
}

export async function settingsXml(zip: JSZip): Promise<string> {
  return (await settingsView(zip)).xml
}

export async function compatibilityMode(zip: JSZip): Promise<number> {
  const { root } = await settingsView(zip)
  if (!root) return 0
  const compat = findChild(root, 'w:compat')
  if (!compat) return 0
  for (const setting of findChildren(compat, 'w:compatSetting')) {
    const attrs = attrsOf(setting)
    if (
      attrs['w:name'] !== 'compatibilityMode' ||
      (attrs['w:uri'] && attrs['w:uri'] !== 'http://schemas.microsoft.com/office/word')
    )
      continue
    const val = attrs['w:val']
    if (val && /^\d{1,3}$/.test(val)) return Number(val)
  }
  return 0
}

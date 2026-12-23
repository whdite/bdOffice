import type { PackageArchive } from './zip'

const typesPath = '[Content_Types].xml'
const mainType = 'application/vnd.openxmlformats-officedocument.presentationml'
const potxType = mainType + '.template.main+xml'

/** Change the main part of a copy only. Keep masters, layouts, themes, notes and media untouched. */
export function templateArchive(source: PackageArchive): PackageArchive {
  const archive = source.forExport()
  const xml = archive.readText(typesPath)
  if (!xml) throw new Error('Missing presentation content types')
  let converted = false
  const types = xml.replace(/<(?:[\w.-]+:)?Override\b[^>]*>/g, (tag) => {
    if (!/\bPartName\s*=\s*["']\/ppt\/presentation\.xml["']/.test(tag)) return tag
    return tag.replace(/(\bContentType\s*=\s*)(["'])(.*?)\2/, (attr, key, quote, type) => {
      if (type !== mainType + '.presentation.main+xml' && type !== potxType) return attr
      converted = true
      return key + quote + potxType + quote
    })
  })
  if (!converted) throw new Error('Not an Open XML PowerPoint presentation')
  archive.entries.set(typesPath, Buffer.from(types, 'utf8'))
  return archive
}

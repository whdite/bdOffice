/** Renderer-only preview payloads. Keep these large visual assets out of
 * agent, CLI and main-process resource graphs. */
import {
  loadVisualSlidePreview,
  isPptMasterPageId,
  PPT_MASTER_EXAMPLE_TEMPLATES,
} from './ppt-master-resources'
import { EXAMPLE_PREVIEW_LOADERS } from './vendor/ppt-master/example-preview-loaders'
import { renderDraftSlide, getSlideTemplate, getSlideLayout } from './draft-layout'
import { nativeTemplatePreview } from './visual-theme'

async function unpack(encoded: string): Promise<Record<string, string>> {
  const bytes = Uint8Array.from(atob(encoded), (c) => c.charCodeAt(0))
  const stream = new Response(bytes).body!.pipeThrough(new DecompressionStream('gzip'))
  return JSON.parse(await new Response(stream).text())
}
function own<T>(table: Record<string, T>, id: string): T | undefined {
  return Object.prototype.hasOwnProperty.call(table, id) ? table[id] : undefined
}
let covers: Promise<Record<string, string>> | undefined
const cache = new Map<string, Promise<Record<string, string>>>()
export async function loadExampleSlidePreview(id: string): Promise<string | undefined> {
  if (!id.startsWith('pm:example/') || !isPptMasterPageId(id)) return
  const collection = id.split('/').slice(0, 2).join('/')
  if (!PPT_MASTER_EXAMPLE_TEMPLATES.some((p) => p.id === collection)) return
  const cover = own(
    await (covers ??= import('./vendor/ppt-master/examples-covers.json').then((m) =>
      unpack(m.default.gzipBase64),
    )),
    id,
  )
  if (cover) return 'data:image/webp;base64,' + cover
  let pack = cache.get(collection)
  if (!pack) {
    const load = own(EXAMPLE_PREVIEW_LOADERS, collection)
    if (!load) return
    pack = load().then(unpack)
    if (cache.size >= 4) cache.delete(cache.keys().next().value!)
    cache.set(collection, pack)
  }
  const data = own(await pack, id)
  return data ? 'data:image/webp;base64,' + data : undefined
}
export async function loadLayeredTemplatePreview(id: string): Promise<string | undefined> {
  if (id.startsWith('pm:example/')) return loadExampleSlidePreview(id)
  if (!id.startsWith('builtin:')) return loadVisualSlidePreview(id)
  const [templateId, role] = id.slice('builtin:'.length).split('/')
  const template = getSlideTemplate(templateId)
  const layout = getSlideLayout(role)
  if (!template || !layout || !template.preferredLayouts.includes(layout.id)) return
  const count = layout.minSections || 0
  const sections = Array.from({ length: count }, (_, i) => ({
    heading: layout.id === 'kpi' ? `0${i + 1}` : `Section ${i + 1}`,
    text: 'Content and key points',
  }))
  const localImage = 'ppt-master://asset/preview'
  const spec = renderDraftSlide(
    {
      layout: layout.id,
      title: layout.id === 'cover' ? template.name : 'Presentation title',
      sections,
      ...(layout.id === 'photo' ? { image: localImage } : {}),
    },
    template.id,
    layout.id === 'photo' ? [localImage] : [],
  )
  return spec ? nativeTemplatePreview(spec) : undefined
}

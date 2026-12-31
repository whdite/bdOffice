import type { RenderSlide } from '@genoffice/pptx-render'
import { createImageLoader } from './image-loader'
import { collectSlideImageUrls } from './slide-image-urls'

/** Rendering a page must not depend on which thumbnails happened to be
 * visible. Keep the previous page for transitions, not the whole deck. */
export async function resolveExportImages(
  pages: readonly RenderSlide[],
  visible: ReadonlyMap<string, HTMLImageElement>,
  previous?: ReadonlyMap<string, HTMLImageElement>,
  signal?: AbortSignal,
) {
  signal?.throwIfAborted()
  const urls = collectSlideImageUrls(pages)
  const result = new Map<string, HTMLImageElement>()
  const missing: string[] = []
  for (const url of urls) {
    const img = previous?.get(url) ?? visible.get(url)
    if (img) result.set(url, img)
    else missing.push(url)
  }
  if (!missing.length) return result
  const loader = createImageLoader((entries) => {
    for (const [k, v] of entries) result.set(k, v)
  })
  const stop = () => loader.dispose()
  const timeout = setTimeout(stop, 30_000)
  signal?.addEventListener('abort', stop, { once: true })
  try {
    loader.load(missing)
    await loader.whenIdle()
    signal?.throwIfAborted()
    if (missing.some((u) => !result.has(u)))
      throw Error('A slide image could not be loaded for export.')
    return result
  } finally {
    signal?.removeEventListener('abort', stop)
    clearTimeout(timeout)
    loader.dispose()
  }
}

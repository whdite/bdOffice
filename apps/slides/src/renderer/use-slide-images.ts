import { useEffect, useMemo, useRef, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import { createImageLoader } from './image-loader'
import { collectSlideImageUrls } from './slide-image-urls'

/** The editor, presenter and audience can have different visible pages.
 * An overlay borrows decoded editor images and owns only the missing ones. */
export function useSlideImages(
  pages: readonly RenderSlide[],
  existing?: ReadonlyMap<string, HTMLImageElement>,
) {
  const [loaded, setLoaded] = useState(() => new Map<string, HTMLImageElement>())
  const loader = useRef<ReturnType<typeof createImageLoader> | null>(null)
  const urls = useMemo(() => collectSlideImageUrls(pages), [pages])
  useEffect(() => {
    if (!loader.current)
      loader.current = createImageLoader(
        (entries) =>
          setLoaded((previous) => {
            const next = new Map(previous)
            for (const [k, v] of entries) next.set(k, v)
            return next
          }),
        6,
        40,
      )
    const needed = existing ? new Set([...urls].filter((u) => !existing.has(u))) : urls
    loader.current.sync(needed)
    setLoaded((previous) => {
      let next: Map<string, HTMLImageElement> | undefined
      for (const u of previous.keys())
        if (!needed.has(u)) {
          next ??= new Map(previous)
          next.delete(u)
        }
      return next ?? previous
    })
  }, [urls, existing])
  useEffect(
    () => () => {
      loader.current?.dispose()
      loader.current = null
    },
    [],
  )
  const images = useMemo(() => {
    if (!existing) return loaded
    const all = new Map(loaded)
    for (const u of urls) {
      const image = existing.get(u)
      if (image) all.set(u, image)
    }
    return all
  }, [existing, loaded, urls])
  return { images, loader }
}

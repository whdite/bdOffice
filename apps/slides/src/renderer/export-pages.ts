/**
 * PDF export pages: every visible slide as vector SVG (text stays text), with
 * the whole-page PNG raster as the safety net for a page the SVG backend
 * cannot build, plus the @font-face CSS the print window needs for them.
 */
import { resolveExportImages } from './export-images-cache'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { ExportPdfPage } from '../shared/ipc'
import { collectExportFontCss } from './export-fonts'
import { fetchExportJpegs } from './export-jpeg'
import { rasterizeSlideNode, renderSlidesToPngBase64 } from './export-render'
import { renderSlideToSvg } from './export-svg'

export interface PdfExportPages {
  pages: ExportPdfPage[]
  fontCss: string
}

export async function renderSlidesToPdfPages(
  slides: RenderSlide[],
  images: Map<string, HTMLImageElement>,
): Promise<PdfExportPages> {
  const pages: ExportPdfPage[] = []
  const fonts = new Set<string>()
  let pageImages: Map<string, HTMLImageElement> | undefined
  for (const [i, slide] of slides.entries()) {
    const current = await resolveExportImages([slide], images, pageImages)
    pageImages = current
    // Preserve original JPEG compression without retaining unrelated pages.
    const originals = new Map<HTMLImageElement, string>()
    for (const [url, dataUrl] of await fetchExportJpegs([...current.keys()])) {
      const img = current.get(url)
      if (img) originals.set(img, dataUrl)
    }
    try {
      const page = await renderSlideToSvg(slide, current, {
        rasterizeNode: (node) => rasterizeSlideNode(node, slide, current),
        idPrefix: `p${i + 1}-`,
        originals,
      })
      for (const f of page.fontFamilies) fonts.add(f)
      pages.push({ svg: page.svg })
    } catch {
      const [png] = await renderSlidesToPngBase64([slide], current)
      pages.push({ png: png ?? '' })
    }
  }
  let fontCss = ''
  try {
    fontCss = await collectExportFontCss(fonts)
  } catch {
    // no embedded faces: the print window falls back to the CSS chains' system fonts
  }
  return { pages, fontCss }
}

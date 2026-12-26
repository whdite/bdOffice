import { afterEach, describe, expect, it, vi } from 'vitest'
import { Schema } from '@tiptap/pm/model'
import { buildBlankDocx, parseDocx } from '@genoffice/docx-engine'
import {
  prefetchFaces,
  resolveDeclaredFace,
  setFontMetricsPlatform,
  setFontMetricsProvider,
} from '../src/renderer/font-resolve'
import {
  cssFontFamily,
  cssRunFontFamily,
  setDocFontTable,
} from '../src/renderer/text-layout/font-rules'
import {
  canReorder,
  paragraphDrag,
  type LayoutBase,
} from '../src/renderer/components/paragraph-direct'
import { copyPrintSheet, watchPrintPages } from '../src/renderer/print-preview-sync'

afterEach(() => {
  setFontMetricsPlatform(undefined)
  setFontMetricsProvider(undefined)
  setDocFontTable(null)
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
  document.body.replaceChildren()
})

describe('Windows Chinese document fonts', () => {
  it('uses SimSun for all three default slots and respects deliberate overrides', async () => {
    for (const options of [undefined, { lang: 'zh-CN' }, { lang: 'en-US', eastAsiaFont: '宋体' }]) {
      const doc = await parseDocx(await buildBlankDocx(options))
      expect(doc.docDefaults).toMatchObject({ eastAsiaFont: '宋体', asciiFont: '宋体' })
    }
    const { docDefaults } = await parseDocx(
      await buildBlankDocx({ lang: 'zh-CN', fontDefault: { name: 'Calibri', halfPoints: 22 } }),
    )
    expect(docDefaults).toMatchObject({ eastAsiaFont: '宋体', asciiFont: 'Calibri' })
    expect(
      (await parseDocx(await buildBlankDocx({ lang: 'ja-JP' }))).docDefaults?.eastAsiaFont,
    ).toBe('Yu Mincho')
  })
  it.each([
    ['仿宋_GB2312', 'FangSong'],
    ['FangSong-GB2312', 'FangSong'],
    ['楷体_GB2312', 'KaiTi'],
    ['KaiTi_GB2312', 'KaiTi'],
    ['黑体_GBK', 'SimHei'],
  ])('prefers %s’s family to broad Han and Latin substitutions', async (name, expected) => {
    setFontMetricsPlatform('Win32')
    setFontMetricsProvider(async () => null)
    await prefetchFaces([name])
    expect(resolveDeclaredFace(name)).toMatchObject({ family: expected, rules: ['windowsCjk'] })
    const css = cssRunFontFamily(name, name)
    expect(css).toContain(expected)
    expect(css).not.toMatch(/Microsoft YaHei|Cambria|KR Theme Latin/)
    expect(cssRunFontFamily('Calibri', name)).toMatch(/^'Calibri'/)
  })
  it('preserves an exact installed name and never uses a vendor lookalike as a generic alias', async () => {
    setFontMetricsPlatform('Win32')
    setFontMetricsProvider(async (name) =>
      name === '仿宋_gb2312'
        ? {
            unitsPerEm: 1000,
            hheaAscender: 801,
            hheaDescender: -199,
            hheaLineGap: 0,
            typoAscender: null,
            typoDescender: null,
            typoLineGap: null,
            winAscent: null,
            winDescent: null,
            useTypoMetrics: false,
            xAvgCharWidth: null,
            codePageRange1: null,
          }
        : null,
    )
    await prefetchFaces(['仿宋_GB2312', '方正仿宋_GBK'])
    expect(resolveDeclaredFace('仿宋_GB2312')).toMatchObject({
      source: 'installed',
      substituted: false,
    })
    expect(cssFontFamily('仿宋_GB2312')).toMatch(/^'仿宋_GB2312'/)
    expect(resolveDeclaredFace('方正仿宋_GBK')?.rules).not.toContain('windowsCjk')
  })
  it('honors a document alias and preserves the Mac compatibility policy', () => {
    setFontMetricsPlatform('Win32')
    setDocFontTable([{ name: '仿宋_GB2312', altName: 'KaiTi' }])
    expect(resolveDeclaredFace('仿宋_GB2312')?.family).toBe('KaiTi')
    expect(cssFontFamily('仿宋_GB2312').indexOf("'KaiTi'")).toBeLessThan(
      cssFontFamily('仿宋_GB2312').indexOf("'FangSong'"),
    )
    setFontMetricsPlatform('MacIntel')
    expect(resolveDeclaredFace('楷体_GB2312')?.family).toBe('Microsoft YaHei')
  })
})

describe('direct paragraph controls', () => {
  const base: LayoutBase = {
    width: 11906,
    body: { left: 1440, right: 10466, inCell: false },
    indents: { left: 0, right: 0, firstLine: 240 },
    before: 0,
    after: 120,
  }
  it('keeps drag results integral, enforces page bounds and clears conflicting units', () => {
    expect(paragraphDrag(base, 'firstLine', 90.4).attrs).toEqual({
      indentFirstLine: 330,
      indentFirstLineChars: null,
    })
    expect(paragraphDrag(base, 'hanging', 360.3).attrs).toEqual({
      indentLeft: 360,
      indentFirstLine: -120,
      indentFirstLineChars: null,
    })
    expect(paragraphDrag(base, 'left', 180.1).attrs).toEqual({ indentLeft: 180 })
    expect(paragraphDrag(base, 'right', -90.1).attrs).toEqual({ indentRight: 90 })
    expect(paragraphDrag(base, 'before', -60.1).attrs).toEqual({
      spaceBefore: 60,
      spaceBeforeAuto: false,
    })
    expect(paragraphDrag(base, 'after', -300).attrs).toEqual({
      spaceAfter: 0,
      spaceAfterAuto: false,
    })
    expect(paragraphDrag(base, 'right', -100000).value).toBeLessThan(
      base.body.right - base.body.left,
    )
  })
  it('blocks crossing tables and section boundaries', () => {
    const schema = new Schema({
      nodes: {
        doc: { content: 'block+' },
        docParagraph: { content: 'text*', group: 'block' },
        docTable: { group: 'block' },
        text: {},
      },
    })
    const p = schema.node('docParagraph', null, schema.text('正文'))
    const doc = schema.node('doc', null, [p, p, p, schema.node('docTable'), p])
    expect(canReorder(doc, 0, 2, [])).toBe(true)
    expect(canReorder(doc, 0, 2, [{ lastBlockIndex: 1 }, { lastBlockIndex: 4 }])).toBe(false)
    expect(canReorder(doc, 2, 4, [])).toBe(false)
    expect(canReorder(doc, 0, -1, [])).toBe(false)
  })
})

describe('printing live sheets', () => {
  it('refreshes on same-count reflow and source replacement, then disconnects', async () => {
    const make = (text: string) => {
      const p = document.createElement('div')
      p.className = 'pagination-preview'
      const sheet = document.createElement('div')
      sheet.className = 'pv-page'
      sheet.textContent = text
      p.append(sheet)
      return p
    }
    const src = make('initial')
    document.body.append(src)
    const frames = new Map<number, FrameRequestCallback>()
    let id = 0
    vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => {
      frames.set(++id, cb)
      return id
    })
    vi.stubGlobal('cancelAnimationFrame', (i: number) => frames.delete(i))
    const flush = async () => {
      await Promise.resolve()
      const pending = [...frames.values()]
      frames.clear()
      pending.forEach((cb) => cb(0))
    }
    const texts: string[] = []
    const stop = watchPrintPages(document.body, (sheets) =>
      texts.push(sheets[0]?.textContent ?? 'empty'),
    )
    try {
      await flush()
      src.firstChild!.textContent = 'changed'
      src.firstChild!.textContent = 'final'
      await flush()
      const replacement = make('replaced')
      src.replaceWith(replacement)
      await flush()
      stop()
      replacement.firstChild!.textContent = 'ignored'
      await flush()
      expect(texts).toEqual(['initial', 'final', 'replaced'])
    } finally {
      stop()
    }
  })
  it('copies the canvas and excludes driver-only styles without modifying the original', () => {
    const p = document.createElement('div')
    p.className = 'pv-page pv-print-skip pv-print-turn'
    p.innerHTML = '<canvas></canvas><span class="pv-pageno">5</span><img loading="lazy">'
    const draw = vi.fn()
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      drawImage: draw,
    } as unknown as CanvasRenderingContext2D)
    const clone = copyPrintSheet(p)
    expect(draw).toHaveBeenCalledWith(p.firstChild, 0, 0)
    expect(clone.className).toBe('pv-page')
    expect(clone.textContent).toBe('')
    expect(clone.querySelector('img')?.getAttribute('loading')).toBe('eager')
    expect(p.textContent).toBe('5')
  })
})

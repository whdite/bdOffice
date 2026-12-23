import {
  A,
  P,
  R,
  child,
  children,
  openPackage,
  packed,
  part,
  serialize,
  stem,
  tags,
  digest,
  type Input,
  type Result,
  type Plan,
} from './package'
import { posix } from 'node:path'
import type JSZip from 'jszip'

const themes = {
  ink: { color: '263854', body: '303D4D', fill: 'F6F8FC', font: '微软雅黑', latin: 'Aptos' },
  ocean: { color: '006B65', body: '163F3C', fill: 'EFF8F5', font: '微软雅黑', latin: 'Aptos' },
  amber: { color: '9A3E16', body: '4E382D', fill: 'FFFAF2', font: '微软雅黑', latin: 'Aptos' },
}
type Theme = typeof themes.ink
export function excludedPages(raw: string, total: number) {
  const out = new Set<number>()
  for (const range of raw
    .trim()
    .split(/[\s,，、]+/)
    .filter(Boolean)) {
    const m = /^(\d+)(?:[-–](\d+))?$/.exec(range)
    if (!m || +m[1]! < 1 || +m[1]! > Number(m[2] ?? m[1]) || Number(m[2] ?? m[1]) > total)
      throw Error('请用有效页码，例如 1,3-5')
    for (let i = Number(m[1]); i <= Number(m[2] ?? m[1]); i++) out.add(i)
  }
  return out
}
async function slideIndex(zip: JSZip) {
  const rels = await part(zip, 'ppt/_rels/presentation.xml.rels')
  const root = await part(zip, 'ppt/presentation.xml')
  const map = new Map(
    Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))
      .filter(
        (x) =>
          x.getAttribute('TargetMode') !== 'External' && x.getAttribute('Type')?.endsWith('/slide'),
      )
      .map((r) => [r.getAttribute('Id'), r.getAttribute('Target') || '']),
  )
  const paths = tags(root, P, 'sldId').map((slide) => {
    const target = map.get(slide.getAttributeNS(R, 'id'))
    if (!target) throw Error('幻灯片关系不完整')
    const f = posix.resolve('/ppt', target.replace(/\\/g, '/')).slice(1)
    if (!f.startsWith('ppt/slides/') || !zip.file(f)) throw Error('缺少幻灯片部件')
    return f
  })
  const size = tags(root, P, 'sldSz')[0]
  const w = Number(size?.getAttribute('cx') || 9144000),
    h = Number(size?.getAttribute('cy') || 6858000)
  if (!Number.isFinite(w + h) || w < 1 || h < 1 || !paths.length || paths.length > 500)
    throw Error('页面比例无效或页数超过 500')
  return { paths, w, h }
}
async function palette(plan: Plan, ref?: Input): Promise<Theme> {
  if (plan.theme !== 'sample') return themes[plan.theme ?? 'ink'] ?? themes.ink
  if (!ref) throw Error('请选择用于提取主题的 PPTX 或 POTX')
  const zip = await openPackage(ref.data, 'pptx')
  const key = Object.keys(zip.files).find((s) => /^ppt\/theme\/theme\d+\.xml$/.test(s))
  if (!key) throw Error('所选模板没有可读取的主题')
  const theme = await part(zip, key)
  const accent = tags(theme, A, 'accent1')[0]
  const font = tags(theme, A, 'majorFont')[0]
  const chinese =
    font &&
    tags(font, A, 'font')
      .find((x) => x.getAttribute('script') === 'Hans')
      ?.getAttribute('typeface')
  const color = child(accent, A, 'srgbClr')?.getAttribute('val') || ''
  const rgb = [0, 2, 4].map((i) => parseInt(color.slice(i, i + 2), 16))
  const dark = rgb
    .map((x) =>
      Math.round(x * 0.69)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
  return {
    ...themes.ink,
    color: /^[A-Fa-f0-9]{6}$/.test(dark) ? dark : themes.ink.color,
    font: chinese || themes.ink.font,
    latin: child(font, A, 'latin')?.getAttribute('typeface') || themes.ink.latin,
  }
}

function newNode(el: Element, ns: string, k: string, before: Node | null = null) {
  const f = el.ownerDocument!.createElementNS(ns, (ns === A ? 'a:' : 'p:') + k)
  el.insertBefore(f, before)
  return f
}
function beforeAny(parent: Element, ns: string, k: string, before: string[]) {
  return (
    child(parent, ns, k) ??
    newNode(parent, ns, k, children(parent, ns).find((x) => before.includes(x.localName)) ?? null)
  )
}
function color(el: Element, value: string) {
  for (const f of children(el, A))
    if (
      ['solidFill', 'noFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(f.localName)
    )
      el.removeChild(f)
  const solid = newNode(
    el,
    A,
    'solidFill',
    children(el, A).find((x) => x.localName !== 'ln') ?? null,
  )
  newNode(solid, A, 'srgbClr').setAttribute('val', value)
}
function protect(shape: Element) {
  const locks = tags(shape, A, 'spLocks')[0]
  const ph = tags(shape, P, 'ph')[0]?.getAttribute('type')
  const name = tags(shape, P, 'cNvPr')[0]?.getAttribute('name') || ''
  return (
    ['dt', 'sldNum', 'ftr', 'hdr'].includes(ph || '') ||
    /logo|商标|标志|水印|页脚|锁定/i.test(name) ||
    ['noMove', 'noTextEdit', 'noResize', 'noSelect'].some((k) =>
      /^(true|1)$/.test(locks?.getAttribute(k) || ''),
    )
  )
}
function updateBox(shape: Element, x: number, y: number, w: number, h: number) {
  const props = child(shape, P, 'spPr')!
  const xf = child(props, A, 'xfrm') ?? newNode(props, A, 'xfrm', props.firstChild)
  const off = child(xf, A, 'off') ?? newNode(xf, A, 'off', xf.firstChild)
  const ext = child(xf, A, 'ext') ?? newNode(xf, A, 'ext')
  for (const [node, key, v] of [
    [off, 'x', x],
    [off, 'y', y],
    [ext, 'cx', w],
    [ext, 'cy', h],
  ] as const)
    node.setAttribute(key, String(Math.round(v)))
}
function polishPanel(shape: Element, theme: Theme, title: boolean, single: boolean) {
  const sp = child(shape, P, 'spPr')!
  const tx = child(shape, P, 'txBody')!
  const body = child(tx, A, 'bodyPr')
  if (body) {
    for (const side of ['lIns', 'rIns', 'tIns', 'bIns'])
      body.setAttribute(side, title ? '0' : side === 'tIns' ? '160000' : '210000')
    body.setAttribute('anchor', title ? 'ctr' : 't')
  }
  if (title) {
    for (const para of children(tx, A, 'p')) {
      const props = child(para, A, 'pPr') ?? newNode(para, A, 'pPr', para.firstChild)
      props.setAttribute('algn', single ? 'ctr' : 'l')
    }
    return
  }
  const geometry = beforeAny(sp, A, 'prstGeom', ['noFill', 'ln', 'effectLst', 'extLst'])
  geometry.setAttribute('prst', 'roundRect')
  const list = child(geometry, A, 'avLst') ?? newNode(geometry, A, 'avLst')
  for (const v of children(list, A, 'gd')) list.removeChild(v)
  const radius = newNode(list, A, 'gd')
  radius.setAttribute('name', 'adj')
  radius.setAttribute('fmla', 'val 3200')
  for (const old of children(sp, A, 'noFill')) sp.removeChild(old)
  const fill = beforeAny(sp, A, 'solidFill', ['ln', 'effectLst', 'scene3d', 'sp3d', 'extLst'])
  newNode(fill, A, 'srgbClr').setAttribute('val', 'FFFFFF')
  const line = beforeAny(sp, A, 'ln', ['effectLst', 'scene3d', 'sp3d', 'extLst'])
  while (line.firstChild) line.removeChild(line.firstChild)
  line.setAttribute('w', '12700')
  const rgb = newNode(newNode(line, A, 'solidFill'), A, 'srgbClr')
  rgb.setAttribute('val', theme.color)
  newNode(rgb, A, 'alpha').setAttribute('val', '20000')
}
function styleText(
  shape: Element,
  theme: Theme,
  title: boolean,
  safe: boolean,
  width: number,
  height: number,
) {
  const box = child(shape, P, 'txBody')!
  const rows = children(box, A, 'p')
  const texts = rows.map((p) =>
    tags(p, A, 't')
      .map((n) => n.textContent || '')
      .join(''),
  )
  const lineCount = (size: number) =>
    texts.reduce(
      (n, s) =>
        n +
        Math.max(
          1,
          Math.ceil(
            ([...s].reduce((m, ch) => m + (ch.charCodeAt(0) < 128 ? 0.57 : 1), 0) * size * 12700) /
              Math.max(1, width - (title ? 0 : 420000)),
          ),
        ),
      0,
    )
  let size = title ? 32 : 21
  while (
    size > (title ? 21 : 15) &&
    lineCount(size) * size * 12700 * 1.4 > height - (title ? 0 : 370000)
  )
    size--
  for (const run of tags(box, A, 'r')) {
    const props = child(run, A, 'rPr') ?? newNode(run, A, 'rPr', run.firstChild)
    const names = ['cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']
    if (taggedLink(props)) continue
    beforeAny(props, A, 'latin', ['ea', ...names]).setAttribute('typeface', theme.latin)
    beforeAny(props, A, 'ea', names).setAttribute('typeface', theme.font)
    if (title) props.setAttribute('b', '1')
    if (safe) {
      props.setAttribute('sz', String(size * 100))
      color(props, title ? theme.color : theme.body)
    }
  }
  return lineCount(size) * size * 12700 * 1.4 > height
}
function taggedLink(props: Element) {
  return !!(child(props, A, 'hlinkClick') || child(props, A, 'hlinkMouseOver'))
}
function fidelity(doc: Document) {
  return digest(
    JSON.stringify([
      tags(doc, A, 't').map((x) => x.textContent),
      tags(doc, P, 'cNvPr').map((n) => n.getAttribute('id')),
      ['timing', 'transition', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].map((n) =>
        tags(doc, P, n).map(serialize),
      ),
    ]),
  )
}

export async function restyleSlides(input: Input, plan: Plan, ref?: Input): Promise<Result> {
  const zip = await openPackage(input.data, 'pptx')
  const { paths, w, h } = await slideIndex(zip)
  const skip = excludedPages(plan.exclude ?? '', paths.length)
  const theme = await palette(plan, ref)
  const preview: string[][] = [['页码', '首段文字', '处理方式', '检查']]
  const before = new Map<string, string>()
  const warnings: number[] = []
  let edited = 0,
    reflow = 0
  for (const [n, key] of paths.entries()) {
    const doc = await part(zip, key)
    const tree = tags(doc, P, 'spTree')[0]
    if (!tree) throw Error('缺少页面对象树')
    const objects = children(tree, P).filter(
      (x) => !['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(x.localName),
    )
    const shapes = objects.filter(
      (x) =>
        x.localName === 'sp' &&
        child(x, P, 'spPr') &&
        child(x, P, 'txBody') &&
        tags(x, A, 't').some((t) => t.textContent?.trim()) &&
        !protect(x),
    )
    const label = tags(doc, A, 't')
      .map((n) => n.textContent)
      .join('')
      .slice(0, 38)
    if (skip.has(n + 1) || !shapes.length) {
      preview.push([String(n + 1), label, skip.has(n + 1) ? '已排除' : '保持原样', '—'])
      continue
    }
    before.set(key, fidelity(doc))
    // Only rebuild simple text layouts. Leave diagrams, groups, photos, rotated
    // objects, populated backgrounds and locked brand elements at authored positions.
    const safe =
      shapes.length === objects.length &&
      !tags(doc, A, 'blip').length &&
      shapes.length <= 5 &&
      !tags(doc, P, 'bg').length &&
      !tags(doc, P, 'timing').length &&
      shapes.every((x) => {
        const sp = child(x, P, 'spPr')!
        const fmt = child(sp, A, 'prstGeom')?.getAttribute('prst')
        return (
          !child(sp, A, 'xfrm')?.getAttribute('rot') &&
          (!fmt || fmt === 'rect') &&
          !children(sp, A).some((z) =>
            ['solidFill', 'gradFill', 'blipFill', 'custGeom', 'pattFill'].includes(z.localName),
          ) &&
          !child(child(x, P, 'txBody'), A, 'bodyPr')?.getAttribute('vert')
        )
      })
    const title =
      shapes.find((x) =>
        ['title', 'ctrTitle'].includes(tags(x, P, 'ph')[0]?.getAttribute('type') || ''),
      ) ??
      (safe &&
      tags(shapes[0]!, A, 't')
        .map((t) => t.textContent)
        .join('').length <= 70
        ? shapes[0]
        : undefined)
    let bodyIndex = 0,
      overflow = false
    const count = shapes.length - (title ? 1 : 0)
    for (const shape of shapes) {
      const isTitle = title === shape
      const columns = count >= 2 ? 2 : 1,
        lines = Math.ceil(Math.max(1, count) / columns)
      const top = title?.nodeType ? 0.26 : 0.09
      const width = w * (isTitle ? 0.88 : (0.9 - (columns - 1) * 0.035) / columns)
      const height = h * (isTitle ? (count ? 0.17 : 0.5) : (0.93 - top) / lines - 0.025)
      if (safe) {
        const x = isTitle ? w * 0.06 : w * 0.05 + (bodyIndex % columns) * (width + w * 0.035)
        const y = isTitle
          ? h * (count ? 0.055 : 0.23)
          : h * top + Math.floor(bodyIndex / columns) * (height + h * 0.025)
        updateBox(shape, x, y, width, height)
        polishPanel(shape, theme, isTitle, count === 0)
      }
      if (!isTitle) bodyIndex++
      if (styleText(shape, theme, isTitle, safe, width, height)) overflow = true
    }
    if (safe) {
      const canvas = tags(doc, P, 'cSld')[0]!
      const bg = newNode(canvas, P, 'bg', tree)
      const bgPr = newNode(bg, P, 'bgPr')
      color(bgPr, theme.fill)
      newNode(bgPr, A, 'effectLst')
      reflow++
    }
    if (overflow) warnings.push(n + 1)
    zip.file(key, serialize(doc))
    edited++
    preview.push([
      String(n + 1),
      label,
      safe ? '重排与配色' : '仅统一字体，保留布局',
      overflow ? '检查文字空间' : safe ? '已重排' : '建议看原页',
    ])
  }
  if (!edited) throw Error('没有可处理的可编辑文本页，请检查排除页码或页面对象')
  const data = await packed(zip)
  const after = await openPackage(data, 'pptx')
  const meta = await slideIndex(after)
  if (meta.w !== w || meta.h !== h || meta.paths.join('|') !== paths.join('|'))
    throw Error('幻灯片顺序或比例复核失败')
  for (const [key, proof] of before) {
    if (fidelity(await part(after, key)) !== proof)
      throw Error('页面文字、图片、图表或动效复核失败')
  }
  return {
    data,
    name: stem(input.name) + '-美化.pptx',
    note:
      paths.length +
      ' 页 · 重排 ' +
      reflow +
      ' 页 · 保留布局调字体 ' +
      (edited - reflow) +
      ' 页 · 文字与对象回读通过' +
      (warnings.length ? '。请复核第 ' + warnings.join('、') + ' 页文字空间' : ''),
    preview: preview.slice(0, 40),
  }
}

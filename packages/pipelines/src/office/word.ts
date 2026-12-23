import {
  W,
  child,
  children,
  digest,
  openPackage,
  packed,
  part,
  serialize,
  stem,
  tags,
  type Input,
  type Plan,
  type Result,
} from './package'

type Role = 'title' | 'h1' | 'h2' | 'h3' | 'body' | 'caption' | 'signature' | 'header' | 'footer'
type Fields = Record<string, Record<string, string>>
type Style = { p: Fields; r: Fields }
const pKeys = [
  'keepNext',
  'keepLines',
  'pageBreakBefore',
  'widowControl',
  'spacing',
  'ind',
  'jc',
  'outlineLvl',
]
const rKeys = ['rFonts', 'b', 'i', 'color', 'spacing', 'sz', 'szCs']
const names: Record<Role, string> = {
  title: '标题',
  h1: '一级标题',
  h2: '二级标题',
  h3: '三级标题',
  body: '正文',
  caption: '题注',
  signature: '落款',
  header: '页眉',
  footer: '页脚',
}
const attr = (el: Element | undefined, k: string) => el?.getAttributeNS(W, k) ?? ''
const text = (p: Element) =>
  tags(p, W, 't')
    .map((n) => n.textContent || '')
    .join('')
    .trim()
function properties(el: Element | undefined, keys: string[]) {
  const out: Fields = {}
  if (!el) return out
  for (const k of keys) {
    const node = child(el, W, k)
    if (!node) continue
    const values: Record<string, string> = {}
    for (const a of Array.from(node.attributes)) {
      if (a.namespaceURI !== W || /^rsid|theme|^id$/i.test(a.localName)) continue
      if (a.value.length <= 180) values[a.localName] = a.value
    }
    if (
      Object.keys(values).length ||
      ['b', 'i', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl'].includes(k)
    )
      out[k] = values
  }
  return out
}
function combine(base: Fields, more: Fields) {
  const out = { ...base }
  for (const [name, props] of Object.entries(more)) {
    out[name] = ['spacing', 'ind', 'rFonts'].includes(name) ? { ...base[name], ...props } : props
  }
  return out
}
function styleIndex(styles: Document | null) {
  const map = new Map<string, Element>()
  let fallback = ''
  for (const el of styles ? tags(styles, W, 'style') : []) {
    const id = attr(el, 'styleId')
    if (id) map.set(id, el)
    if (attr(el, 'type') === 'paragraph' && attr(el, 'default') === '1') fallback = id
  }
  return (p: Element) => {
    const props = child(p, W, 'pPr')
    const id = attr(child(props, W, 'pStyle'), 'val') || fallback
    const chain: Element[] = []
    let current = map.get(id)
    while (current && !chain.includes(current) && chain.length < 20) {
      chain.unshift(current)
      current = map.get(attr(child(current, W, 'basedOn'), 'val'))
    }
    const style: Style = { p: {}, r: {} }
    for (const item of [...chain, p]) {
      style.p = combine(style.p, properties(child(item, W, 'pPr'), pKeys))
      style.r = combine(style.r, properties(child(item, W, 'rPr'), rKeys))
    }
    const run = children(p, W, 'r').find((r) => child(r, W, 't')?.textContent?.trim())
    style.r = combine(style.r, properties(child(run, W, 'rPr'), rKeys))
    const label = (attr(child(map.get(id), W, 'name'), 'val') + ' ' + id).toLowerCase()
    return { style, label }
  }
}
function identify(value: string, label: string, style: Style, first: boolean): Role {
  if (/(?:^|\s)(?:title|标题|文档标题)(?:\s|$)/.test(label)) return 'title'
  if (/caption|题注/.test(label) || /^[图表]\s*\d/.test(value)) return 'caption'
  const n =
    /(?:heading|标题)\s*([1-3])/i.exec(label)?.[1] || String(Number(style.p.outlineLvl?.val) + 1)
  if (['1', '2', '3'].includes(n)) return ('h' + n) as Role
  if (/^(第[一二三四五六七八九十百\d]+[章节条]|[一二三四五六七八九十]+、)/.test(value)) return 'h1'
  if (/^(?:[（(][一二三四五六七八九十]+[）)]|\d+\.\d+\s)/.test(value)) return 'h2'
  if (/^\d+\.\d+\.\d+\s/.test(value)) return 'h3'
  if (/^(甲方签|乙方签|签字|盖章|\d{4}年\d{1,2}月\d{1,2}日$)/.test(value)) return 'signature'
  if (first && value.length <= 50 && !/[。；，：！？]$/.test(value)) return 'title'
  return 'body'
}
function profile(kind: Plan['profile'], role: Role): Style {
  const formal = kind === 'official',
    thesis = kind === 'academic'
  const heading = ['h1', 'h2', 'h3'].includes(role)
  const title = role === 'title',
    small = ['header', 'footer', 'caption'].includes(role)
  const size = small
    ? 21
    : title
      ? formal
        ? 44
        : 36
      : heading
        ? role === 'h1' && thesis
          ? 32
          : formal
            ? 32
            : 28
        : formal
          ? 32
          : 24
  const font =
    title && formal
      ? '方正小标宋简体'
      : heading && role === 'h2' && formal
        ? '楷体'
        : heading || title
          ? '黑体'
          : formal && !small
            ? '仿宋'
            : '宋体'
  const p: Fields = {
    jc: {
      val: title || small ? 'center' : role === 'signature' ? 'right' : heading ? 'left' : 'both',
    },
    ind:
      role === 'body'
        ? { firstLineChars: '200', firstLine: String(size * 20) }
        : { firstLine: '0' },
    spacing: {
      before: heading ? '200' : '0',
      after: title ? '240' : heading ? '100' : '0',
      line: formal && !small ? '560' : thesis ? '360' : '320',
      lineRule: formal && !small ? 'exact' : 'auto',
    },
    widowControl: { val: '1' },
  }
  if (heading || title) p.keepNext = { val: '1' }
  if (heading) p.outlineLvl = { val: String(Number(role[1]) - 1) }
  const r: Fields = {
    rFonts: { eastAsia: font, ascii: 'Times New Roman', hAnsi: 'Times New Roman' },
    sz: { val: String(size) },
    szCs: { val: String(size) },
  }
  if ((heading || title) && !formal) r.b = { val: '1' }
  return { r, p }
}

const order: Record<string, string[]> = {
  pPr: 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(
    ' ',
  ),
  rPr: 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split(
    ' ',
  ),
  sectPr:
    'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid sectPrChange'.split(
      ' ',
    ),
}
function apply(parent: Element, kind: string, fields: Fields) {
  if (!Object.keys(fields).length) return
  const d = parent.ownerDocument!,
    prefix = parent.prefix || 'w'
  let props = kind === 'sectPr' ? parent : child(parent, W, kind)
  if (!props) {
    props = d.createElementNS(W, prefix + ':' + kind)
    parent.insertBefore(props, parent.firstChild)
  }
  const sequence = order[kind]!
  for (const [name, attributes] of Object.entries(fields)) {
    const old = child(props, W, name)
    const item = d.createElementNS(W, prefix + ':' + name)
    for (const [k, v] of Object.entries(attributes)) item.setAttributeNS(W, prefix + ':' + k, v)
    if (old) props.replaceChild(item, old)
    else
      props.insertBefore(
        item,
        children(props, W).find((v) => sequence.indexOf(v.localName) > sequence.indexOf(name)) ??
          null,
      )
  }
}
function protectedParagraph(el: Element) {
  for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) {
    if (
      ['tbl', 'txbxContent', 'sdt', 'ins', 'del', 'moveFrom', 'moveTo'].includes(
        (n as Element).localName,
      )
    )
      return true
  }
  return !!(
    tags(el, W, 'fldChar').length ||
    tags(el, W, 'instrText').length ||
    tags(el, W, 'drawing').length ||
    child(child(el, W, 'pPr'), W, 'numPr')
  )
}
function fingerprint(d: Document) {
  const keys = [
    't',
    'delText',
    'instrText',
    'fldChar',
    'drawing',
    'tbl',
    'hyperlink',
    'ins',
    'del',
    'sectPr',
    'headerReference',
    'footerReference',
    'footnoteReference',
    'p',
  ]
  return digest(
    JSON.stringify(
      keys.map((k) =>
        tags(d, W, k).map((n) => [
          n.textContent?.slice(0, k === 'p' || k === 'tbl' ? 0 : undefined),
          attr(n, 'id'),
        ]),
      ),
    ),
  )
}
function describe(style: Style) {
  return (
    [
      style.r.rFonts?.eastAsia || style.r.rFonts?.ascii,
      style.r.sz?.val ? Number(style.r.sz.val) / 2 + ' 磅' : '',
      style.p.spacing?.line
        ? style.p.spacing.lineRule === 'exact'
          ? Number(style.p.spacing.line) / 20 + ' 磅行距'
          : (Number(style.p.spacing.line) / 240).toFixed(2) + ' 倍行距'
        : '',
    ]
      .filter(Boolean)
      .join(' · ') || '沿用原设置'
  )
}
async function model(input: Input) {
  const zip = await openPackage(input.data, 'docx')
  const doc = await part(zip, 'word/document.xml')
  const styleOf = styleIndex(
    zip.file('word/styles.xml') ? await part(zip, 'word/styles.xml') : null,
  )
  const samples = new Map<Role, Style[]>()
  const roles = new Map<Element, Role>()
  let first = true
  for (const p of tags(doc, W, 'p')) {
    const line = text(p)
    if (!line || protectedParagraph(p)) continue
    const { label, style } = styleOf(p)
    if (/(?:^|\s)toc\d*|目录\s*\d/.test(label)) continue
    const type = identify(line, label, style, first)
    first = false
    roles.set(p, type)
    const list = samples.get(type) ?? []
    list.push(style)
    samples.set(type, list)
  }
  const choices = new Map<Role, Style>()
  for (const [kind, items] of samples) {
    // The most common run/paragraph format avoids teaching a one-off highlighted run.
    const count = new Map<string, number>()
    let best = 0
    for (const item of items) {
      const key = JSON.stringify(item)
      const n = (count.get(key) ?? 0) + 1
      count.set(key, n)
      if (n > best) {
        choices.set(kind, item)
        best = n
      }
    }
  }
  const sections = tags(doc, W, 'sectPr').filter(
    (p) => p.parentNode?.nodeName.split(':').pop() !== 'sectPrChange',
  )
  return { zip, doc, roles, sections, choices, styleOf }
}

export async function formatWord(input: Input, plan: Plan, reference?: Input): Promise<Result> {
  const source = await model(input)
  const sample = plan.profile === 'sample' && reference ? await model(reference) : null
  if (plan.profile === 'sample' && !sample) throw Error('请添加一份 Word 范文或选择模板')
  const { doc, zip, roles, sections, choices } = source
  if (tags(doc, W, 'altChunk').length || !roles.size) throw Error('未找到可安全排版的正文段落')
  const hash = fingerprint(doc)
  const spec = plan.profile
  const counts = new Map<Role, number>()
  let changed = 0
  for (const [p, role] of roles) {
    const layout = sample ? sample.choices.get(role) : profile(spec, role)
    if (!layout || (!Object.keys(layout.p).length && !Object.keys(layout.r).length)) continue
    apply(p, 'pPr', layout.p)
    for (const r of children(p, W, 'r')) {
      if (!child(r, W, 't') || child(child(r, W, 'rPr'), W, 'rStyle')) continue
      const style = { ...layout.r }
      if (role === 'body') {
        delete style.b
        delete style.i
        delete style.color
      }
      apply(r, 'rPr', style)
    }
    counts.set(role, (counts.get(role) ?? 0) + 1)
    changed++
  }
  if (!changed) throw Error('范文与原稿没有可匹配的段落格式，请检查范文样式')
  const margin =
    spec === 'official'
      ? { top: '2098', bottom: '1984', left: '1587', right: '1474' }
      : { top: '1440', bottom: '1440', left: spec === 'contract' ? '1701' : '1440', right: '1440' }
  let pageCount = 0
  for (const [i, sec] of sections.entries()) {
    const ref = sample?.sections[Math.min(i, sample.sections.length - 1)]
    if (sample && !ref) continue
    const geometry: Fields = ref
      ? properties(ref, ['pgMar', 'pgSz', 'docGrid'])
      : { pgMar: { ...margin, header: '850', footer: '850', gutter: '0' } }
    if (!ref && attr(child(sec, W, 'pgSz'), 'orient') === 'landscape') continue
    if (
      ref &&
      (attr(child(sec, W, 'pgSz'), 'orient') === 'landscape') !==
        (attr(child(ref, W, 'pgSz'), 'orient') === 'landscape')
    )
      continue
    apply(sec, 'sectPr', geometry)
    pageCount++
  }
  // Reuse only typography from a matching sample part. Never transplant header
  // text, relationships, section IDs, page fields, or an institution's logo.
  const sectionChecks = new Map<string, string>()
  if (sample) {
    for (const kind of ['header', 'footer'] as const) {
      const names = (keys: string[]) =>
        keys.filter((name) => new RegExp('^word/' + kind + '[0-9]*[.]xml$').test(name)).sort()
      const target = names(Object.keys(zip.files))
      const sourceParts = names(Object.keys(sample.zip.files))
      if (!sourceParts.length) continue
      for (const [n, key] of target.entries()) {
        const template = await part(sample.zip, sourceParts[Math.min(n, sourceParts.length - 1)]!)
        const ref = tags(template, W, 'p').find((p) => text(p) && !protectedParagraph(p))
        if (!ref) continue
        const { style } = sample.styleOf(ref)
        if (!Object.keys(style.p).length && !Object.keys(style.r).length) continue
        const header = await part(zip, key)
        const before = fingerprint(header)
        let touched = 0
        for (const p of tags(header, W, 'p')) {
          if (!text(p) || protectedParagraph(p)) continue
          const { spacing, ind, jc } = style.p
          apply(p, 'pPr', { ...(spacing && { spacing }), ...(ind && { ind }), ...(jc && { jc }) })
          for (const run of children(p, W, 'r')) {
            if (child(run, W, 't')) apply(run, 'rPr', style.r)
          }
          touched++
        }
        if (touched) {
          zip.file(key, serialize(header))
          sectionChecks.set(key, before)
        }
      }
    }
  }
  const serialized = serialize(doc)
  zip.file('word/document.xml', serialized)
  const data = await packed(zip)
  const checked = await openPackage(data, 'docx')
  const verified = await part(checked, 'word/document.xml')
  for (const [name, before] of sectionChecks)
    if (fingerprint(await part(checked, name)) !== before) throw Error('页眉页脚内容校验失败')
  for (const key of ['rPr', 'sectPr']) {
    const proof = (d: Document) => digest(JSON.stringify(tags(d, W, key).map(serialize)))
    if (proof(doc) !== proof(verified)) throw Error('字体或节属性回读失败')
  }
  if (
    hash !== fingerprint(verified) ||
    tags(verified, W, 'sectPr').length !== tags(doc, W, 'sectPr').length
  )
    throw Error('正文或文档对象核验失败')
  const expected = tags(doc, W, 'pPr').map(serialize)
  const actual = tags(verified, W, 'pPr').map(serialize)
  if (digest(JSON.stringify(expected)) !== digest(JSON.stringify(actual)))
    throw Error('段落样式回读失败')
  const total = tags(doc, W, 'p').length
  const all = tags(doc, W, 't')
    .map((n) => n.textContent)
    .join(' ')
  const alerts: string[] = []
  if (sectionChecks.size) alerts.push('同步并回读 ' + sectionChecks.size + ' 个页眉或页脚部件')
  if (
    spec === 'academic' &&
    !tags(doc, W, 'instrText').some((f) => /\bTOC\b/i.test(f.textContent ?? ''))
  )
    alerts.push('未找到自动目录域')
  if (spec === 'contract' && !/甲方|乙方|签署|签字|盖章/.test(all))
    alerts.push('请核对合同主体和签署区')
  if (spec === 'official' && !/年\s*\d{1,2}\s*月/.test(all)) alerts.push('请核对成文日期')
  if (total > changed)
    alerts.push('保留原样 ' + (total - changed) + ' 段（含表格、域、空行或未匹配段落）')
  const preview = [
    ['识别类型', '段数', '原稿常用格式', '应用格式'],
    ...[...counts].map(([kind, n]) => [
      names[kind],
      String(n),
      describe(choices.get(kind)!),
      describe(sample?.choices.get(kind) ?? profile(spec, kind)),
    ]),
  ]
  return {
    name: stem(input.name) + '-排版.docx',
    data,
    preview,
    note: [
      changed + ' 段 · ' + pageCount + ' 个节的页面设置 · 文字与对象结构回读通过',
      ...alerts,
    ].join('。'),
  }
}

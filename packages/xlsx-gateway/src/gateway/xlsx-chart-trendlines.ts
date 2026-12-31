import {
  chartTrendlineEditsSchema,
  type ChartTrendline,
  type TrendlineEdits,
} from '../shared/chart-trendlines'
import { childElements, localName, type ChildElement } from './xlsx-xml-children'
import {
  fitScatterTrendline,
  numericChartValue,
  type ScatterPoint,
} from '../domain/chart-trendline'

/** c:ptCount describes the source domain, including missing points, but
 * c:pt is sparse. Dropping a blank must not move subsequent X/Y pairs. */
export function scatterPointXml(
  values: readonly (number | undefined)[],
  blanks: readonly number[] = [],
): string {
  const gaps = new Set(blanks)
  return values
    .map((value, i) =>
      value === undefined || gaps.has(i) ? '' : `<c:pt idx="${i}"><c:v>${value}</c:v></c:pt>`,
    )
    .join('')
}

const child = (node: ChildElement, name: string) =>
  childElements(node.inner).find((c) => localName(c.name) === name)
const attr = (node: ChildElement, key: 'idx' | 'val') =>
  new RegExp(`\\s${key}\\s*=\\s*["']([^"']*)["']`).exec(node.xml.slice(0, node.openSize))?.[1]

/** Update only the requested options. Keep vendor styling, the label's
 * layout and name, and extension lists; do not rewrite an entire series. */
export function trendlineXml(line: ChartTrendline, prefix = 'c:', existing?: ChildElement): string {
  const children = existing ? childElements(existing.inner) : []
  const retain = (name: string) => children.find((item) => localName(item.name) === name)?.xml ?? ''
  const tag = (name: string, value: string | number | undefined) =>
    value === undefined ? '' : `<${prefix}${name} val="${value}"/>`
  const equation = !!line.showEquation,
    rSquared = !!line.showRSquared
  const body =
    retain('name') +
    retain('spPr') +
    tag('trendlineType', line.type) +
    tag('order', line.type === 'poly' ? (line.order ?? 2) : undefined) +
    tag('period', line.type === 'movingAvg' ? (line.period ?? 2) : undefined) +
    tag('forward', line.forward) +
    tag('backward', line.backward) +
    tag('intercept', line.intercept) +
    tag('dispRSqr', Number(rSquared)) +
    tag('dispEq', Number(equation)) +
    (equation || rSquared ? retain('trendlineLbl') : '') +
    retain('extLst')
  return existing ? withInner(existing, body) : `<${prefix}trendline>${body}</${prefix}trendline>`
}

function withInner(node: ChildElement, inner: string) {
  if (node.openSize === node.xml.length) throw Error('Expected a non-empty chart element.')
  return (
    node.xml.slice(0, node.openSize) + inner + node.xml.slice(node.openSize + node.inner.length)
  )
}

function numericCache(axis: ChildElement | undefined) {
  if (!axis) return
  const reference = child(axis, 'numRef')
  const cache = reference ? child(reference, 'numCache') : child(axis, 'numLit')
  if (!cache) return
  const result = new Map<number, number>()
  for (const entry of childElements(cache.inner)) {
    if (localName(entry.name) !== 'pt') continue
    const i = Number(attr(entry, 'idx')),
      v = numericChartValue(child(entry, 'v')?.inner)
    if (Number.isSafeInteger(i) && i >= 0 && v !== undefined) result.set(i, v)
  }
  return result
}

function replaceLines(ser: ChildElement, lines: ChartTrendline[]) {
  const kids = childElements(ser.inner)
  const prefix = ser.name.slice(0, ser.name.lastIndexOf(':') + 1)
  const old = kids.filter((n) => n.name === prefix + 'trendline')
  if (lines.length) {
    const xs = kids.find((k) => localName(k.name) === 'xVal')
    const ys = kids.find((k) => localName(k.name) === 'yVal')
    if (!ys) throw Error('Scatter series is missing its Y values.')
    const x = numericCache(xs),
      y = numericCache(ys)
    // A reference-only series can be hydrated from the sheet by the live
    // editor. Never invent zero samples to stand in for an absent cache.
    if (y && (!xs || x)) {
      const samples: ScatterPoint[] = []
      for (const [index, value] of y) {
        const coord = x ? x.get(index) : index
        if (coord !== undefined) samples.push({ x: coord, y: value, index })
      }
      samples.sort((a, b) => a.index - b.index)
      for (const trend of lines) {
        const fit = fitScatterTrendline(samples, trend)
        if (!fit.ok) throw Error('Cannot fit trendline: ' + fit.reason)
      }
    }
  }
  // Match curves of the same kind first when a preceding curve is removed.
  const available = [...old]
  const same = lines.map((line) => {
    const i = available.findIndex((entry) => {
      const type = child(entry, 'trendlineType')
      return type && attr(type, 'val') === line.type
    })
    if (i !== -1) return available.splice(i, 1)[0]
  })
  const xml = lines
    .map((line, i) => {
      const prior = same[i] ?? available.shift()
      return trendlineXml(
        line,
        prior ? prior.name.slice(0, prior.name.lastIndexOf(':') + 1) : prefix,
        prior,
      )
    })
    .join('')
  // CT_ScatterSer places trendlines after dLbls and before errBars/xVal.
  const anchor = kids.find(
    (k) =>
      k.name === prefix + 'errBars' ||
      k.name === prefix + 'xVal' ||
      k.name === prefix + 'yVal' ||
      k.name === prefix + 'smooth' ||
      k.name === prefix + 'extLst',
  )
  const end = anchor?.start ?? ser.inner.length
  if (old.some((item) => item.start >= end)) throw Error('Unexpected scatter series order.')
  let before = ser.inner.slice(0, end)
  for (const item of old.reverse())
    before = before.slice(0, item.start) + before.slice(item.start + item.xml.length)
  return withInner(ser, before + xml + ser.inner.slice(end))
}

/** Walk only direct plot/series children. Nested extension payloads and
 * untouched plot bytes must survive a change to another series. */
export function setScatterTrendlines(xml: string, updates: TrendlineEdits) {
  const edits = chartTrendlineEditsSchema.parse(updates)
  const remaining = new Set(Object.keys(edits))
  let index = 0,
    seenPlot = false
  function rewrite(input: string, parent: string): string {
    let result = '',
      last = 0
    for (const node of childElements(input)) {
      const tag = localName(node.name)
      let replacement: string
      if (
        (tag === 'chartSpace' && parent === '') ||
        (tag === 'chart' && (parent === 'chartSpace' || !parent)) ||
        (tag === 'plotArea' && (parent === 'chart' || !parent))
      ) {
        replacement = withInner(node, rewrite(node.inner, tag))
      } else if (tag === 'scatterChart' && (parent === 'plotArea' || !parent)) {
        if (seenPlot) throw Error('Select a single scatter chart.')
        seenPlot = true
        replacement = withInner(node, rewrite(node.inner, tag))
      } else if (tag === 'ser' && parent === 'scatterChart') {
        const key = String(index++)
        if (!remaining.delete(key)) continue
        replacement = replaceLines(node, edits[key]!)
      } else if (parent === 'plotArea' && tag.endsWith('Chart')) {
        throw Error('Trendline editing requires a scatter chart.')
      } else continue
      result += input.slice(last, node.start) + replacement
      last = node.start + node.xml.length
    }
    return result + input.slice(last)
  }
  const result = rewrite(xml, '')
  if (!seenPlot) throw Error('Trendline editing requires a scatter chart.')
  if (remaining.size) throw Error('Unknown scatter series index ' + [...remaining][0] + '.')
  return result
}

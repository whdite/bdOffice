import type { ChartTrendline, TrendlineEdits } from '../shared/chart-trendlines'
import type { ChartSeriesVisualState } from './chart-visual'

export type ScatterPoint = { x: number; y: number; index: number }
export type FitError = 'notEnough' | 'distinctX' | 'positiveX' | 'positiveY' | 'period' | 'numeric'
export type ScatterFit =
  | { ok: false; reason: FitError }
  | { ok: true; points: { x: number; y: number }[]; equation?: string; rSquared?: number }

export function numericChartValue(value: unknown): number | undefined {
  if (typeof value !== 'number' && (typeof value !== 'string' || !value.trim())) return
  const n = Number(value)
  return Number.isFinite(n) ? n : undefined
}

export function chartNumbers(input: readonly unknown[]) {
  const blanks: number[] = []
  const values = input.map((v, i) => {
    const n = numericChartValue(v)
    if (n === undefined) blanks.push(i)
    return n ?? 0
  })
  return { values, blanks }
}

// Text-only categories use the same ordinal X domain as the XLSX writer.
// Never turn gaps, errors or a missing numeric coordinate into an observed 0.
export function scatterCoordinates(categories: readonly string[], count: number) {
  const numeric = categories.slice(0, count).map(numericChartValue)
  const ordinal =
    categories.length === 0 ||
    (!numeric.some((v) => v !== undefined) &&
      categories.some((v) => v.trim() !== '' && !v.startsWith('#')))
  return { ordinal, xValues: Array.from({ length: count }, (_, i) => (ordinal ? i : numeric[i])) }
}

export function scatterSamples(
  series: Pick<ChartSeriesVisualState, 'categories' | 'values' | 'blanks'>,
) {
  const { xValues } = scatterCoordinates(series.categories, series.values.length)
  const blanks = new Set(series.blanks ?? [])
  const points: ScatterPoint[] = []
  for (const [index, y] of series.values.entries()) {
    const x = xValues[index]
    if (x !== undefined && Number.isFinite(y) && !blanks.has(index)) points.push({ x, y, index })
  }
  return points
}

function horner(coef: readonly number[], x: number) {
  let y = 0
  for (let j = coef.length - 1; j >= 0; --j) y = y * x + coef[j]!
  return y
}

// Incremental QR by Givens rotations. Work in a centered, scaled domain
// instead of solving normal equations on large raw X (dates, timestamps).
function fitPolynomial(data: readonly { x: number; y: number }[], degree: number, fixed?: number) {
  let min = Infinity,
    max = -Infinity
  for (const { x } of data) {
    min = Math.min(x, min)
    max = Math.max(x, max)
  }
  if (max <= min) return
  const center = fixed === undefined ? min / 2 + max / 2 : 0
  const scale = Math.max(Math.abs(max - center), Math.abs(min - center))
  if (!Number.isFinite(scale) || scale === 0) return
  const n = degree + Number(fixed === undefined)
  const matrix = Array.from({ length: n }, () => new Float64Array(n + 1))
  const row = new Float64Array(n + 1)
  for (const { x, y } of data) {
    const t = (x - center) / scale
    let power = fixed === undefined ? 1 : t
    for (let i = 0; i < n; i++) {
      row[i] = power
      power *= t
    }
    row[n] = y - (fixed ?? 0)
    for (let j = 0; j < n; j++) {
      const base = matrix[j]!
      const a = base[j]!,
        b = row[j]!
      if (!b) continue
      const r = Math.hypot(a, b),
        c = a / r,
        s = b / r
      for (let k = j; k <= n; k++) {
        const u = base[k]!,
          v = row[k]!
        base[k] = c * u + s * v
        row[k] = c * v - s * u
      }
    }
  }
  const coef = Array<number>(n).fill(0)
  for (let j = n - 1; j >= 0; j--) {
    const base = matrix[j]!
    if (Math.abs(base[j]!) <= Number.EPSILON * Math.max(data.length, n) * 8) return
    let y = base[n]!
    for (let k = j + 1; k < n; k++) y -= base[k]! * coef[k]!
    coef[j] = y / base[j]!
  }
  if (fixed !== undefined) coef.unshift(fixed)
  if (!coef.every(Number.isFinite)) return
  const evaluate = (x: number) => horner(coef, (x - center) / scale)
  // Undo the affine change of variable only for display, never for plotting.
  let expanded = [coef[degree]!]
  for (let j = degree - 1; j >= 0; j--) {
    const next = Array<number>(expanded.length + 1).fill(0)
    next[0] = coef[j]!
    expanded.forEach((c, i) => {
      next[i] = next[i]! - c * (center / scale)
      next[i + 1] = next[i + 1]! + c / scale
    })
    expanded = next
  }
  return { coef, expanded, center, scale, evaluate }
}

function num(n: number) {
  return Number(n.toPrecision(6)).toString()
}
function formula(c: number[], variable: string) {
  const terms: string[] = []
  const powers = ['', '', '²', '³', '⁴', '⁵', '⁶']
  for (let j = c.length - 1; j >= 0; j--) {
    const a = c[j]!
    if (a === 0) continue
    const sign = a < 0 ? (terms.length ? ' − ' : '−') : terms.length ? ' + ' : ''
    const value = num(Math.abs(a))
    terms.push(sign + (j && value === '1' ? '' : value) + (j ? variable + powers[j]! : ''))
  }
  return terms.join('') || '0'
}

export function fitScatterTrendline(
  data: readonly ScatterPoint[],
  line: ChartTrendline,
): ScatterFit {
  if (data.length < 2) return { ok: false, reason: 'notEnough' }
  if (line.type === 'movingAvg') {
    const period = line.period ?? 2
    if (period < 2 || period >= data.length) return { ok: false, reason: 'period' }
    const points: { x: number; y: number }[] = []
    let sum = 0
    for (let i = 0; i < data.length; i++) {
      sum += data[i]!.y
      if (i >= period) sum -= data[i - period]!.y
      if (i >= period - 1) points.push({ x: data[i]!.x, y: sum / period })
    }
    if (!points.every((p) => Number.isFinite(p.y))) return { ok: false, reason: 'numeric' }
    return { ok: true, points }
  }
  const logX = line.type === 'log' || line.type === 'power',
    logY = line.type === 'exp' || line.type === 'power'
  const degree = line.type === 'poly' ? (line.order ?? 2) : 1
  if (data.length <= degree) return { ok: false, reason: 'notEnough' }
  if (logX && data.some((p) => p.x <= 0)) return { ok: false, reason: 'positiveX' }
  if (logY && (data.some((p) => p.y <= 0) || (line.intercept ?? 1) <= 0))
    return { ok: false, reason: 'positiveY' }
  const points = data.map((p) => ({ x: logX ? Math.log(p.x) : p.x, y: logY ? Math.log(p.y) : p.y }))
  const fixed =
    line.intercept === undefined ? undefined : logY ? Math.log(line.intercept) : line.intercept
  const fit = fitPolynomial(points, degree, fixed)
  if (!fit) return { ok: false, reason: 'distinctX' }
  let min = Infinity,
    max = -Infinity,
    mean = 0
  for (const [i, { x }] of data.entries()) {
    min = Math.min(min, x)
    max = Math.max(max, x)
    mean += (points[i]!.y - mean) / (i + 1)
  }
  // Exponential and power regressions are fitted in log-Y space.
  let residual = 0,
    total = 0,
    magnitude = 0,
    maxAbsX = 0
  for (const p of points) {
    residual += (fit.evaluate(p.x) - p.y) ** 2
    total += (p.y - (fixed === 0 && !logY ? 0 : mean)) ** 2
    magnitude = Math.max(magnitude, Math.abs(p.y))
    maxAbsX = Math.max(maxAbsX, Math.abs(p.x))
  }
  const ratio = total > 0 ? residual / total : NaN
  const rSquared = Number.isFinite(ratio)
    ? Math.abs(1 - ratio) < 1e-14
      ? 0
      : 1 - ratio
    : undefined
  // Remove only roundoff in the displayed equation. A tiny coefficient
  // can be essential at large X, so compare its largest contribution to Y,
  // not its raw size. Curve samples and the score retain full precision.
  const noise = magnitude * Number.EPSILON * (degree + 1) * 32
  const display = fit.expanded.map((a, i) => (Math.abs(a) * maxAbsX ** i <= noise ? 0 : a))
  if (!display.every(Number.isFinite)) return { ok: false, reason: 'numeric' }
  const variable = line.type === 'log' ? ' ln(x)' : 'x'
  let equation = 'y = ' + formula(display, variable)
  if (logY) {
    const a = Math.exp(display[0]!)
    if (!Number.isFinite(a) || a === 0) return { ok: false, reason: 'numeric' }
    equation =
      'y = ' +
      num(a) +
      (logX ? ' · x^(' + num(display[1]!) + ')' : ' · e^(' + num(display[1]!) + 'x)')
  }
  // A rounded expanded equation can lose every useful digit on large
  // offsets. Use centered coefficients when that would change the fit.
  if (!logX && !logY) {
    const rounded = display.map((x) => Number(num(x)))
    if (points.some((p) => Math.abs(horner(rounded, p.x) - fit.evaluate(p.x)) > magnitude * 1e-4)) {
      const delta = fit.center < 0 ? ' + ' + Math.abs(fit.center) : ' − ' + fit.center
      equation =
        'y = ' +
        formula(
          fit.coef.map((a) => (Math.abs(a) <= noise ? 0 : a)),
          't',
        ) +
        ', t = (x' +
        delta +
        ') / ' +
        num(fit.scale)
    }
  }
  const left = logX ? Math.max(min - (line.backward ?? 0), min / 1024) : min - (line.backward ?? 0)
  const right = max + (line.forward ?? 0)
  const count = line.type === 'linear' ? 1 : 96
  const curve = []
  for (let i = 0; i <= count; i++) {
    const x =
      i === 0
        ? left
        : i === count
          ? right
          : logX
            ? Math.exp(Math.log(left) + ((Math.log(right) - Math.log(left)) * i) / count)
            : left + ((right - left) * i) / count
    const raw = fit.evaluate(logX ? Math.log(x) : x)
    const y = logY ? Math.exp(raw) : raw
    if (!Number.isFinite(x) || !Number.isFinite(y)) return { ok: false, reason: 'numeric' }
    curve.push({ x, y })
  }
  return { ok: true, points: curve, equation, ...(rSquared === undefined ? {} : { rSquared }) }
}

export function validateScatterTrends(
  chart: {
    chartTypes: readonly string[]
    series: readonly Pick<ChartSeriesVisualState, 'categories' | 'values' | 'blanks'>[]
  },
  edits: TrendlineEdits,
) {
  if (chart.chartTypes.length !== 1 || chart.chartTypes[0] !== 'scatterChart')
    throw Error('Trendline editing requires a scatter chart.')
  for (const [key, lines] of Object.entries(edits)) {
    const series = chart.series[Number(key)]
    if (!series) throw Error('Unknown scatter series index ' + key + '.')
    const samples = scatterSamples(series)
    for (const line of lines) {
      const result = fitScatterTrendline(samples, line)
      if (!result.ok)
        throw Error(
          'Cannot fit ' + line.type + ' trendline on series ' + key + ': ' + result.reason + '.',
        )
    }
  }
}

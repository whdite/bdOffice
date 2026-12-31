import { useId, useLayoutEffect, useRef, useState, type ReactNode } from 'react'
import { Dropdown } from '@genoffice/ui'
import type {
  ChartSeriesVisualState,
  ChartVisualState,
} from '@genoffice/xlsx-gateway/domain/chart-visual'
import {
  fitScatterTrendline,
  scatterSamples,
  type ScatterFit,
  type ScatterPoint,
  type FitError,
} from '@genoffice/xlsx-gateway/domain/chart-trendline'
import {
  TRENDLINE_TYPES,
  MAX_TRENDLINES,
  type ChartTrendline,
  type TrendlineEdits,
} from '@genoffice/xlsx-gateway/shared/chart-trendlines'
import { useI18n, type StringKey, type TFunc } from './i18n/locale'

type Kind = ChartTrendline['type']
const titles: Record<Kind, StringKey> = {
  linear: 'appTrendLinear',
  log: 'appTrendLog',
  exp: 'appTrendExp',
  power: 'appTrendPower',
  poly: 'appTrendPoly',
  movingAvg: 'appTrendMoving',
}

function trendlines(series: ChartSeriesVisualState): ChartTrendline[] {
  if (series.trendlines) return series.trendlines
  // Earlier sidecars only reported the first trendline's type.
  const type = TRENDLINE_TYPES.find((x) => x === series.trendline)
  return type ? [{ type }] : []
}

function fitIssue(t: TFunc, reason: FitError, line: ChartTrendline) {
  switch (reason) {
    case 'period':
      return t('appTrendCount', { n: (line.period ?? 2) + 1 })
    case 'notEnough':
      return t('appTrendCount', { n: line.type === 'poly' ? (line.order ?? 2) + 1 : 2 })
    case 'distinctX':
      return t('appTrendDistinct', { n: line.type === 'poly' ? (line.order ?? 2) + 1 : 2 })
    case 'positiveX':
      return t('appTrendPositive', { axis: 'X' })
    case 'positiveY':
      return t('appTrendPositive', { axis: 'Y' })
    default:
      return t('appTrendInvalid')
  }
}

function valuesLabel(
  fit: Extract<ScatterFit, { ok: true }>,
  showEquation = true,
  showRSquared = true,
) {
  return [
    showEquation ? fit.equation : '',
    showRSquared && fit.rSquared !== undefined ? 'R² = ' + Number(fit.rSquared.toPrecision(6)) : '',
  ]
    .filter(Boolean)
    .join(' · ')
}

function changeKind(line: ChartTrendline, type: Kind): ChartTrendline {
  if (line.type === type) return line
  if (type === 'movingAvg') return { type, period: 2 }
  return {
    type,
    ...(type === 'poly' ? { order: 2 } : {}),
    showEquation: !!line.showEquation,
    showRSquared: !!line.showRSquared,
  }
}

/** Operate on one series at a time. Edits travel through the same journal
 * and undo/redo path as other chart options; the cells are never changed. */
export function ScatterTrendEditor({
  chart,
  selected,
  onChange,
}: {
  chart: ChartVisualState
  selected: number
  onChange: (lines: TrendlineEdits) => void
}) {
  const { t } = useI18n()
  const [selectedIndex, setSelected] = useState(selected)
  const [problem, setProblem] = useState('')
  const index = chart.series[selectedIndex] ? selectedIndex : 0
  const source = chart.series[index]
  if (!source) return null
  const samples = scatterSamples(source)
  const current = trendlines(source)
  const change = (i: number, next: ChartTrendline | null) => {
    setProblem('')
    const updated = current.slice()
    if (next) {
      const fit = fitScatterTrendline(samples, next)
      if (!fit.ok) {
        setProblem(fitIssue(t, fit.reason, next))
        return
      }
      updated[i] = next
    } else updated.splice(i, 1)
    onChange({ [index]: updated })
  }
  return (
    <div className="pane-section scatter-trend-editor">
      <strong>{t('appTrendline')}</strong>
      <label>
        {t('appSeries')}
        <Dropdown
          ariaLabel={t('appSeries')}
          value={String(index)}
          options={chart.series.map((s, i) => ({
            value: String(i),
            label: s.name || t('appSeriesN', { n: i + 1 }),
          }))}
          onPick={(v) => {
            setProblem('')
            setSelected(Number(v))
          }}
        />
      </label>
      {current.map((line, i) => {
        const fit = fitScatterTrendline(samples, line)
        const moving = line.type === 'movingAvg'
        const update = (patch: Partial<ChartTrendline>) => change(i, { ...line, ...patch })
        return (
          <div className="scatter-trend-options" key={index + '-' + i + '-' + line.type}>
            <label>
              {t('appTrendline')} {current.length > 1 ? i + 1 : ''}
              <Dropdown
                ariaLabel={t('appTrendline')}
                value={line.type}
                options={TRENDLINE_TYPES.map((type) => ({ value: type, label: t(titles[type]) }))}
                onPick={(v) => change(i, changeKind(line, v as Kind))}
              />
            </label>
            {(moving || line.type === 'poly') && (
              <label>
                {t(moving ? 'appTrendPeriod' : 'appTrendOrder')}
                <input
                  type="number"
                  min={2}
                  max={Math.max(2, Math.min(moving ? 255 : 6, samples.length - 1))}
                  key={moving ? line.period : line.order}
                  defaultValue={(moving ? line.period : line.order) ?? 2}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') e.currentTarget.blur()
                  }}
                  onBlur={(e) => {
                    const input = e.currentTarget
                    const n = input.valueAsNumber
                    if (Number.isInteger(n) && input.validity.valid) {
                      if (n !== ((moving ? line.period : line.order) ?? 2))
                        update(moving ? { period: n } : { order: n })
                    }
                    input.value = String((moving ? line.period : line.order) ?? 2)
                  }}
                />
              </label>
            )}
            {!moving && (
              <>
                <label>
                  {t('appTrendEquation')}
                  <input
                    type="checkbox"
                    checked={!!line.showEquation}
                    onChange={(e) => update({ showEquation: e.target.checked })}
                  />
                </label>
                <label>
                  {t('appTrendR2')}
                  <input
                    type="checkbox"
                    checked={!!line.showRSquared}
                    disabled={fit.ok && fit.rSquared === undefined && !line.showRSquared}
                    onChange={(e) => update({ showRSquared: e.target.checked })}
                  />
                </label>
              </>
            )}
            {fit.ok ? (
              !moving && <output dir="ltr">{valuesLabel(fit)}</output>
            ) : (
              <span role="status">{fitIssue(t, fit.reason, line)}</span>
            )}
            <button type="button" onClick={() => change(i, null)}>
              {t('appTrendRemove')}
            </button>
          </div>
        )
      })}
      {problem && <div role="alert">{problem}</div>}
      {current.length < MAX_TRENDLINES && (
        <button
          type="button"
          className="scatter-trend-add"
          onClick={() => change(current.length, { type: 'linear' })}
        >
          <span aria-hidden="true">＋</span>
          {t('appTrendAdd')}
        </button>
      )}
    </div>
  )
}

/** The dedicated shortcut should not hide the requested fit behind the
 * full formatting pane. Prefer clear space below a chart near the right edge. */
export function ScatterTrendPanel({
  children,
  onClose,
}: {
  children: ReactNode
  onClose: () => void
}) {
  const { t } = useI18n()
  const ref = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const panel = ref.current
    if (!panel) return
    const position = () => {
      const chart = document
        .querySelector<HTMLElement>('.shape-editable.selected .xlsx-chart')
        ?.getBoundingClientRect()
      const width = panel.offsetWidth
      let top = 140
      let left = window.innerWidth - width - 12
      if (chart && chart.right + 8 > left && chart.bottom > top) {
        if (window.innerHeight - 50 - chart.bottom >= 276) top = chart.bottom + 8
        else if (chart.left > width + 24) left = 12
      }
      panel.style.left = Math.max(6, left) + 'px'
      panel.style.top = top + 'px'
      panel.style.maxHeight = Math.max(130, window.innerHeight - top - 38) + 'px'
    }
    position()
    window.addEventListener('resize', position)
    return () => window.removeEventListener('resize', position)
  }, [])
  return (
    <div
      ref={ref}
      className="chart-format-pane scatter-trend-panel"
      role="region"
      aria-label={t('appTrendline')}
    >
      <header>
        <strong>{t('appTrendline')}</strong>
        <button aria-label={t('appClose')} onClick={onClose}>
          ✕
        </button>
      </header>
      {children}
    </div>
  )
}

type SeriesPoints = { series: ChartSeriesVisualState; samples: ScatterPoint[]; color: string }
type Bounds = { min: number; max: number }

export function ScatterTrendPlots({
  series,
  x,
  y,
}: {
  series: SeriesPoints[]
  x: Bounds
  y: Bounds
}) {
  const clip = useId()
  const plots = series.flatMap(({ series: s, samples, color }, index) =>
    trendlines(s).flatMap((line, order) => {
      const fit = fitScatterTrendline(samples, line)
      if (!fit.ok) return []
      const text = valuesLabel(fit, !!line.showEquation, !!line.showRSquared)
      // Do not clamp individual estimates to manual axis bounds. A clipped
      // slope must leave the plot instead of running along the top or bottom.
      const path = fit.points.map((p) => [
        60 + ((p.x - x.min) / (x.max - x.min)) * 520,
        280 - ((p.y - y.min) / (y.max - y.min)) * 240,
      ])
      if (path.some((pair) => pair.some((n) => !Number.isFinite(n)))) return []
      return [
        { color, index, order, line, text, coordinates: path.map((p) => p.join(',')).join(' ') },
      ]
    }),
  )
  if (!plots.length) return null
  const labels = plots.filter((p) => p.text)
  const height = Math.min(22, 222 / Math.max(1, labels.length))
  return (
    <g pointerEvents="none" className="scatter-trends">
      <defs>
        <clipPath id={clip}>
          <rect x="60" y="40" width="520" height="240" />
        </clipPath>
      </defs>
      <g clipPath={`url(#${clip})`}>
        {plots.map(({ color, index, order, line, coordinates }) => (
          <g
            key={index + '-' + order}
            fill="none"
            strokeLinejoin="round"
            strokeDasharray={order % 2 === 0 ? '8 5' : '3 4'}
          >
            {/* Keep a collinear fit visible over an existing connected series. */}
            <polyline points={coordinates} stroke="white" strokeWidth="4.5" opacity="0.94" />
            <polyline
              data-trendline={line.type}
              data-series={index}
              points={coordinates}
              stroke={color}
              strokeWidth="2.7"
              style={{ filter: 'brightness(0.68)' }}
            />
          </g>
        ))}
      </g>
      {labels.map(({ color, index, order, text }, i) => {
        const size = Math.min(height * 0.75, 480 / (Math.max(text.length, 1) * 0.6))
        const baseline = 43 + (i + 1) * height
        return (
          <g key={index + '-' + order} transform={`translate(67 ${baseline})`}>
            <line
              x1="0"
              x2="20"
              y1={-size * 0.33}
              y2={-size * 0.33}
              stroke={color}
              strokeWidth="3"
              strokeDasharray={order % 2 === 0 ? '8 4' : '3 3'}
            />
            <text
              data-trendline-label={index}
              x="27"
              y="0"
              fill={color}
              stroke="white"
              strokeWidth="3"
              style={{ paintOrder: 'stroke', fontSize: size, fontWeight: 600, direction: 'ltr' }}
            >
              {text}
            </text>
          </g>
        )
      })}
    </g>
  )
}

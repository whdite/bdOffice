import { availableParallelism, freemem, totalmem } from 'node:os'

export type OfficePerformanceMode = 'auto' | 'economy' | 'responsive'
export function isOfficePerformanceMode(mode: unknown): mode is OfficePerformanceMode {
  return mode === 'auto' || mode === 'economy' || mode === 'responsive'
}
const GIB = 2 ** 30

// Host preference only. An editor tool cannot request a larger memory budget.
let currentMode: OfficePerformanceMode = isOfficePerformanceMode(process.env.BDO_PERFORMANCE_MODE)
  ? process.env.BDO_PERFORMANCE_MODE
  : 'auto'
export function setOfficePerformanceMode(value: unknown) {
  currentMode = isOfficePerformanceMode(value) ? value : 'auto'
}
export function officePerformanceMode() {
  return currentMode
}

export interface ResourceSample {
  total: number
  available: number
  parallelism: number
}

export function officeResources(
  mode: OfficePerformanceMode = currentMode,
  sample: ResourceSample = {
    total: totalmem(),
    available: freemem(),
    parallelism: availableParallelism(),
  },
) {
  const total = Number.isFinite(sample.total) && sample.total > 0 ? sample.total : 8 * GIB
  const lowCpu = sample.parallelism <= 4
  const pressure =
    Number.isFinite(sample.available) &&
    sample.available >= 0 &&
    sample.available < Math.max(512 * 2 ** 20, Math.min(total * 0.09, 1.5 * GIB))
  const economy =
    pressure || mode === 'economy' || (mode === 'auto' && (total <= 8 * GIB || lowCpu))
  // A spare sheet costs about one full renderer. Under Auto it only
  // pays for itself during an actual series of workbook opens.
  const prewarm = economy
    ? 'never'
    : mode === 'responsive'
      ? 'always'
      : sample.available >= 2.5 * GIB
        ? 'burst'
        : 'never'
  return { mode, total, economy, pressure, prewarm } as const
}
export type OfficeResources = ReturnType<typeof officeResources>

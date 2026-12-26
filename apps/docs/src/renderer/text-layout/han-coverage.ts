import { chineseVendorFallback } from '@genoffice/font-metrics/resolve'

const keyOf = (name: string) => name.normalize('NFKC').trim().toLowerCase()

// Coverage is process-local. Avoid treating OS/2 charset bits alone
// as coverage: some Latin fonts set East Asian code page bits in error.
const measured = new Map<string, boolean>()
const probed = new Map<string, boolean>()
export function forgetHanProbes(families: readonly string[]) {
  for (const family of families) probed.delete(keyOf(family))
}
export function noteHanCoverage(name: string, present: boolean | null | undefined) {
  if (typeof present === 'boolean') measured.set(keyOf(name), present)
}
export function clearHanCoverage() {
  measured.clear()
  probed.clear()
}
export function knownHanFamily(name: string): boolean {
  const key = keyOf(name)
  const hit = measured.get(key) ?? probed.get(key)
  return hit ?? chineseVendorFallback(key) !== undefined
}

/** Synchronous fallback for the very first pick of an unrecognised face.
 * Compare the ink bounds, not merely advance widths (ideographs share 1em).
 * Both stacks must be distinguishable on this machine without the tested
 * font and converge with it. Never mutate a later selection on IPC return. */
export function probeHanFamily(name: string): boolean {
  const key = keyOf(name)
  if (measured.has(key)) return measured.get(key)!
  if (probed.has(key)) return probed.get(key)!
  if (
    !key ||
    /["',\\\x00-\x1f]/.test(key) ||
    typeof document === 'undefined' ||
    typeof CanvasRenderingContext2D === 'undefined'
  )
    return false
  const ctx = document.createElement('canvas').getContext('2d')
  if (!ctx) return false
  const serif = '"SimSun","Songti SC","Noto Serif CJK SC",serif'
  const sans = '"Microsoft YaHei","PingFang SC","Noto Sans CJK SC",sans-serif'
  const ink = (family: string, glyph: string) => {
    ctx.font = '47px ' + family
    const m = ctx.measureText(glyph)
    return [
      m.width,
      m.actualBoundingBoxLeft,
      m.actualBoundingBoxRight,
      m.actualBoundingBoxAscent,
      m.actualBoundingBoxDescent,
    ].join('/')
  }
  let different = 0
  for (const glyph of '中文天地人民') {
    if (ink(serif, glyph) === ink(sans, glyph)) continue
    if (ink('"' + key + '",' + serif, glyph) !== ink('"' + key + '",' + sans, glyph)) {
      different = 0
      break
    }
    different++
  }
  const ok = different >= 3
  // A negative can be corrected by the actual cmap arriving over IPC.
  if (probed.size >= 1024) probed.delete(probed.keys().next().value!)
  probed.set(key, ok)
  return ok
}

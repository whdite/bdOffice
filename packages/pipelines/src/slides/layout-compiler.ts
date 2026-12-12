/**
 * Declarative layout compiler for PageSpec: expands high-level `row`, `col`,
 * `grid`, and `card` containers into flat, integer-aligned PageSpec elements
 * before schema validation and PPTX emission.
 *
 * Pure TypeScript with zero Node dependencies so both the main-process PPTX
 * builder (`page-spec.ts`) and browser-side retheming (`visual-theme.ts`)
 * share identical geometry math.
 */

export interface SpecLayoutPadding {
  l?: number
  t?: number
  r?: number
  b?: number
}

export interface SpecRow {
  type: 'row'
  x?: number
  y?: number
  w?: number
  h?: number
  gap?: number
  weights?: number[]
  align?: 'top' | 'center' | 'bottom' | 'stretch'
  children: unknown[]
}

export interface SpecCol {
  type: 'col'
  x?: number
  y?: number
  w?: number
  h?: number
  gap?: number
  weights?: number[]
  align?: 'left' | 'center' | 'right' | 'stretch'
  children: unknown[]
}

export interface SpecGrid {
  type: 'grid'
  x?: number
  y?: number
  w?: number
  h?: number
  cols: number
  gap?: number
  gapX?: number
  gapY?: number
  children: unknown[]
}

export interface SpecCard {
  type: 'card'
  x?: number
  y?: number
  w?: number
  h?: number
  shape?: string
  fill?: unknown
  stroke?: unknown
  radius?: number
  adjustments?: Record<string, number>
  shadow?: unknown
  glow?: unknown
  rotation?: number
  padding?: number | SpecLayoutPadding
  gap?: number
  weights?: number[]
  direction?: 'col' | 'row'
  align?: string
  children?: unknown[]
}

export type SpecLayoutContainer = SpecRow | SpecCol | SpecGrid | SpecCard

const CONTAINER_TYPES = new Set(['row', 'col', 'grid', 'card'])
const MAX_DEPTH = 6
const MAX_EXPANDED = 64

interface Rect {
  x: number
  y: number
  w: number
  h: number
}

function asObj(v: unknown): Record<string, unknown> {
  return v && typeof v === 'object' && !Array.isArray(v) ? (v as Record<string, unknown>) : {}
}

function finiteNum(v: unknown): number | undefined {
  return typeof v === 'number' && Number.isFinite(v) ? v : undefined
}

function clamp(v: number, lo: number, hi: number): number {
  return Math.max(lo, Math.min(hi, v))
}

export function isLayoutContainer(el: unknown): boolean {
  const t = asObj(el).type
  return typeof t === 'string' && CONTAINER_TYPES.has(t)
}

function resolveBox(rec: Record<string, unknown>, inherited?: Rect): Rect | null {
  const x = finiteNum(rec.x) ?? inherited?.x
  const y = finiteNum(rec.y) ?? inherited?.y
  const w = finiteNum(rec.w) ?? inherited?.w
  const h = finiteNum(rec.h) ?? inherited?.h
  if (x === undefined || y === undefined || w === undefined || h === undefined) return null
  if (w < 1 || h < 1) return null
  return {
    x: Math.round(x),
    y: Math.round(y),
    w: Math.max(1, Math.round(w)),
    h: Math.max(1, Math.round(h)),
  }
}

/**
 * Allocate 1D spans along an axis (`total` px) for `children` with `gap` px
 * between adjacent items. Honors:
 * 1) explicit container `weights` array (when length matches children);
 * 2) explicit per-child size (`child[sizeKey]`) mixed with flexible siblings
 *    (optionally weighted via `child.weight` or `child.flex`);
 * 3) even distribution when no weights or explicit sizes are set.
 * Uses cumulative rounding so children land seamlessly inside `origin..origin+total`.
 */
function allocateSpans(
  origin: number,
  total: number,
  children: unknown[],
  gap: number,
  sizeKey: 'w' | 'h',
  weightsRaw: unknown,
): Array<{ pos: number; size: number }> {
  const count = children.length
  if (count === 0) return []
  const effGap = count > 1 ? clamp(Math.round(gap), 0, Math.max(0, Math.floor((total - count) / (count - 1)))) : 0
  const available = Math.max(count, total - effGap * (count - 1))

  // 1) Explicit container weights array
  if (
    Array.isArray(weightsRaw) &&
    weightsRaw.length === count &&
    weightsRaw.every((v) => typeof v === 'number' && Number.isFinite(v) && v > 0)
  ) {
    const weights = weightsRaw as number[]
    const sum = weights.reduce((a, b) => a + b, 0)
    const spans: Array<{ pos: number; size: number }> = []
    let acc = 0
    for (let i = 0; i < count; i++) {
      const startOffset = Math.round((acc / sum) * available)
      acc += weights[i]!
      const endOffset = i === count - 1 ? available : Math.round((acc / sum) * available)
      const size = Math.max(1, endOffset - startOffset)
      spans.push({ pos: origin + startOffset + i * effGap, size })
    }
    return spans
  }

  // 2) Mixed fixed explicit child sizes + flex siblings
  const fixedSizes: Array<number | null> = children.map((child) => {
    const rec = asObj(child)
    const explicit = finiteNum(rec[sizeKey])
    return explicit !== undefined && explicit > 0 ? explicit : null
  })
  const fixedCount = fixedSizes.filter((v) => v !== null).length
  const flexCount = count - fixedCount

  const rawSizes = new Array<number>(count)
  if (fixedCount > 0 && flexCount > 0) {
    const fixedSum = fixedSizes.reduce<number>((a, b) => a + (b ?? 0), 0)
    const scale = fixedSum > available - flexCount ? (available - flexCount) / Math.max(1, fixedSum) : 1
    let usedFixed = 0
    for (let i = 0; i < count; i++) {
      if (fixedSizes[i] !== null) {
        rawSizes[i] = Math.max(1, fixedSizes[i]! * scale)
        usedFixed += rawSizes[i]!
      }
    }
    const rem = Math.max(flexCount, available - usedFixed)
    const flexWeights = children.map((child, i) => {
      if (fixedSizes[i] !== null) return 0
      const rec = asObj(child)
      const w = finiteNum(rec.weight) ?? finiteNum(rec.flex)
      return w !== undefined && w > 0 ? w : 1
    })
    const flexWeightSum = flexWeights.reduce((a, b) => a + b, 0) || flexCount
    for (let i = 0; i < count; i++) {
      if (fixedSizes[i] === null) {
        rawSizes[i] = (rem * flexWeights[i]!) / flexWeightSum
      }
    }
  } else if (fixedCount === count) {
    // All children gave explicit sizes: scale proportionally if total exceeds available;
    // otherwise honor their exact sizes sequentially.
    const fixedSum = fixedSizes.reduce<number>((a, b) => a + (b ?? 0), 0)
    const scale = fixedSum > available ? available / Math.max(1, fixedSum) : 1
    for (let i = 0; i < count; i++) {
      rawSizes[i] = Math.max(1, fixedSizes[i]! * scale)
    }
  } else {
    // All flex: support optional child.weight / child.flex, otherwise equal split
    const flexWeights = children.map((child) => {
      const rec = asObj(child)
      const w = finiteNum(rec.weight) ?? finiteNum(rec.flex)
      return w !== undefined && w > 0 ? w : 1
    })
    const sum = flexWeights.reduce((a, b) => a + b, 0) || count
    for (let i = 0; i < count; i++) {
      rawSizes[i] = (available * flexWeights[i]!) / sum
    }
  }

  const spans: Array<{ pos: number; size: number }> = []
  let acc = 0
  const totalRaw = rawSizes.reduce((a, b) => a + b, 0)
  const fillFull = Math.abs(totalRaw - available) <= 1.5
  for (let i = 0; i < count; i++) {
    const startOffset = Math.round(acc)
    acc += rawSizes[i]!
    const endOffset = i === count - 1 && fillFull ? available : Math.round(acc)
    const size = Math.max(1, endOffset - startOffset)
    spans.push({ pos: origin + startOffset + i * effGap, size })
  }
  return spans
}

function crossAlign(
  origin: number,
  containerSpan: number,
  childExplicit: number | undefined,
  align: string | undefined,
  mode: 'row' | 'col',
): { pos: number; size: number } {
  if (childExplicit === undefined || childExplicit <= 0 || align === 'stretch') {
    return { pos: origin, size: containerSpan }
  }
  const size = Math.max(1, Math.min(containerSpan, Math.round(childExplicit)))
  if (align === 'center') {
    return { pos: origin + Math.round((containerSpan - size) / 2), size }
  }
  if ((mode === 'row' && align === 'bottom') || (mode === 'col' && align === 'right')) {
    return { pos: origin + (containerSpan - size), size }
  }
  return { pos: origin, size }
}

function resolvePadding(raw: unknown, box: Rect): { l: number; t: number; r: number; b: number } {
  let l = 20
  let t = 20
  let r = 20
  let b = 20
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    l = t = r = b = clamp(Math.round(raw), 0, 200)
  } else if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
    const rec = raw as SpecLayoutPadding
    l = clamp(Math.round(finiteNum(rec.l) ?? 20), 0, 200)
    t = clamp(Math.round(finiteNum(rec.t) ?? 20), 0, 200)
    r = clamp(Math.round(finiteNum(rec.r) ?? 20), 0, 200)
    b = clamp(Math.round(finiteNum(rec.b) ?? 20), 0, 200)
  }
  // Ensure inner content area stays positive even on compact cards
  if (l + r >= box.w) {
    const half = Math.max(0, Math.floor((box.w - 2) / 2))
    l = half
    r = half
  }
  if (t + b >= box.h) {
    const half = Math.max(0, Math.floor((box.h - 2) / 2))
    t = half
    b = half
  }
  return { l, t, r, b }
}

/**
 * Expand any declarative `row`, `col`, `grid`, or `card` layout containers into
 * flat PageSpec elements with exact integer pixel coordinates. Non-container
 * elements pass through unchanged in exact array order.
 */
export function expandLayoutContainers(rawElements: unknown[]): {
  elements: unknown[]
  warnings: string[]
} {
  const out: unknown[] = []
  const warnings: string[] = []

  const emit = (node: unknown, inherited: Rect | undefined, depth: number): void => {
    if (out.length >= MAX_EXPANDED) return
    if (!node || typeof node !== 'object' || Array.isArray(node)) {
      out.push(node)
      return
    }
    const rec = node as Record<string, unknown>
    const type = rec.type

    if (typeof type !== 'string' || !CONTAINER_TYPES.has(type)) {
      if (inherited) {
        const clone: Record<string, unknown> = { ...rec }
        clone.x = inherited.x
        clone.y = inherited.y
        clone.w = inherited.w
        clone.h = inherited.h
        delete clone.weight
        delete clone.flex
        out.push(clone)
      } else {
        out.push(node)
      }
      return
    }

    if (depth >= MAX_DEPTH) {
      warnings.push(`layout container "${type}" exceeded max nesting depth ${MAX_DEPTH}, dropped`)
      return
    }

    const box = resolveBox(rec, inherited)
    if (!box) {
      warnings.push(`layout container "${type}" is missing a valid box (x, y, w, h), dropped`)
      return
    }

    if (type === 'row') {
      const children = Array.isArray(rec.children) ? rec.children : []
      if (children.length === 0) return
      const gap = finiteNum(rec.gap) ?? 16
      const align = typeof rec.align === 'string' ? rec.align : undefined
      const spans = allocateSpans(box.x, box.w, children, gap, 'w', rec.weights)
      for (let i = 0; i < children.length; i++) {
        const child = children[i]
        const childRec = asObj(child)
        const cross = crossAlign(box.y, box.h, finiteNum(childRec.h), align, 'row')
        emit(
          child,
          { x: spans[i]!.pos, y: cross.pos, w: spans[i]!.size, h: cross.size },
          depth + 1,
        )
      }
      return
    }

    if (type === 'col') {
      const children = Array.isArray(rec.children) ? rec.children : []
      if (children.length === 0) return
      const gap = finiteNum(rec.gap) ?? 12
      const align = typeof rec.align === 'string' ? rec.align : undefined
      const spans = allocateSpans(box.y, box.h, children, gap, 'h', rec.weights)
      for (let i = 0; i < children.length; i++) {
        const child = children[i]
        const childRec = asObj(child)
        const cross = crossAlign(box.x, box.w, finiteNum(childRec.w), align, 'col')
        emit(
          child,
          { x: cross.pos, y: spans[i]!.pos, w: cross.size, h: spans[i]!.size },
          depth + 1,
        )
      }
      return
    }

    if (type === 'grid') {
      const children = Array.isArray(rec.children) ? rec.children : []
      if (children.length === 0) return
      const cols = clamp(Math.floor(finiteNum(rec.cols) ?? 2), 1, 12)
      const rows = Math.ceil(children.length / cols)
      const baseGap = finiteNum(rec.gap) ?? 16
      const gapX = clamp(Math.round(finiteNum(rec.gapX) ?? baseGap), 0, 200)
      const gapY = clamp(Math.round(finiteNum(rec.gapY) ?? baseGap), 0, 200)
      const colSpans = allocateSpans(
        box.x,
        box.w,
        Array.from({ length: cols }, () => ({})),
        gapX,
        'w',
        undefined,
      )
      const rowSpans = allocateSpans(
        box.y,
        box.h,
        Array.from({ length: rows }, () => ({})),
        gapY,
        'h',
        undefined,
      )
      for (let i = 0; i < children.length; i++) {
        const r = Math.floor(i / cols)
        const c = i % cols
        emit(
          children[i],
          {
            x: colSpans[c]!.pos,
            y: rowSpans[r]!.pos,
            w: colSpans[c]!.size,
            h: rowSpans[r]!.size,
          },
          depth + 1,
        )
      }
      return
    }

    if (type === 'card') {
      const radius = finiteNum(rec.radius)
      const shape =
        typeof rec.shape === 'string' && rec.shape.trim()
          ? rec.shape.trim()
          : radius === 0
            ? 'rect'
            : 'roundRect'
      const adjustments =
        rec.adjustments && typeof rec.adjustments === 'object' && !Array.isArray(rec.adjustments)
          ? rec.adjustments
          : shape === 'roundRect'
            ? { adj: clamp(Math.round(radius ?? 10000), 0, 50000) }
            : undefined
      const hasFill = rec.fill !== undefined && rec.fill !== null
      const hasStroke = rec.stroke !== undefined && rec.stroke !== null
      const backdrop: Record<string, unknown> = {
        type: 'shape',
        shape,
        x: box.x,
        y: box.y,
        w: box.w,
        h: box.h,
        ...(hasFill ? { fill: rec.fill } : {}),
        ...(hasStroke
          ? { stroke: rec.stroke }
          : !hasFill
            ? { stroke: { color: '#CBD5E1', widthPt: 1 } }
            : {}),
        ...(adjustments ? { adjustments } : {}),
        ...(rec.shadow !== undefined ? { shadow: rec.shadow } : {}),
        ...(rec.glow !== undefined ? { glow: rec.glow } : {}),
        ...(rec.rotation !== undefined ? { rotation: rec.rotation } : {}),
      }
      out.push(backdrop)

      const children = Array.isArray(rec.children) ? rec.children : []
      if (children.length === 0) return
      const pad = resolvePadding(rec.padding, box)
      const inner: Rect = {
        x: box.x + pad.l,
        y: box.y + pad.t,
        w: Math.max(1, box.w - pad.l - pad.r),
        h: Math.max(1, box.h - pad.t - pad.b),
      }
      const dir = rec.direction === 'row' ? 'row' : 'col'
      emit(
        {
          type: dir,
          x: inner.x,
          y: inner.y,
          w: inner.w,
          h: inner.h,
          gap: finiteNum(rec.gap) ?? (dir === 'row' ? 12 : 10),
          ...(rec.weights !== undefined ? { weights: rec.weights } : {}),
          ...(rec.align !== undefined ? { align: rec.align } : {}),
          children,
        },
        inner,
        depth + 1,
      )
    }
  }

  for (const el of rawElements) {
    emit(el, undefined, 0)
  }
  return { elements: out, warnings }
}

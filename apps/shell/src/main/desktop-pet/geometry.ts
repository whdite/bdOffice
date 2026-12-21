import {
  DEFAULT_PET_PREFERENCES,
  type PetLayout,
  type PetPreferences,
  type PetRect,
  type PetSize,
} from '../../shared/desktop-pet-api'

export interface Point {
  x: number
  y: number
}
export const PET_SIZES: Record<PetSize, number> = { small: 108, medium: 138, large: 174 }
const clamp = (v: number, lo: number, hi: number) => Math.round(Math.min(hi, Math.max(lo, v)))

export function petPreferences(raw: unknown): PetPreferences {
  if (!raw || typeof raw !== 'object') return { ...DEFAULT_PET_PREFERENCES }
  const p = raw as Partial<PetPreferences>
  return {
    enabled: p.enabled === true,
    size: p.size === 'small' || p.size === 'large' ? p.size : 'medium',
    alerts: p.alerts !== false,
    ...(p.suggestions === false ? { suggestions: false } : {}),
    ...(p.wandering === false ? { wandering: false } : {}),
  }
}
export function storedPoint(value: unknown): Point | undefined {
  const p = value as Point | null
  if (!p || !Number.isSafeInteger(p.x) || !Number.isSafeInteger(p.y)) return
  return { x: p.x, y: p.y }
}

/** Persist the dog's centre in device-independent screen pixels, never the panel's top-left. */
export function placePet(
  area: PetRect,
  requested: Point | undefined,
  size: PetSize,
  open: boolean,
  contentHeight = 154,
) {
  const edge = 6
  const w = Math.max(1, area.width - edge * 2)
  const h = Math.max(1, area.height - edge * 2)
  const x = area.x + edge
  const y = area.y + edge
  const side = Math.min(PET_SIZES[size], w, Math.max(1, Math.floor(h * 0.46)))
  const half = Math.floor(side / 2)
  const width = Math.min(w, open ? 358 : Math.max(204, side + 100))
  const gap = 4
  const cx = clamp(requested?.x ?? x + w - half - 32, x + half, x + w - (side - half))
  const cy = clamp(requested?.y ?? y + h - half - 22, y + half, y + h - (side - half))
  const above = cy >= y + h / 2
  const free = (above ? cy - y : y + h - cy) - half - gap - 5
  const requestedHeight = Number.isFinite(contentHeight) ? clamp(contentHeight, 120, 380) : 154
  const panelH = Math.max(1, Math.min(requestedHeight, h - side - gap - 8, Math.max(216, free)))
  const height = Math.min(h, open ? panelH + side + gap + 8 : side + 54)
  const left = clamp(cx - width / 2, x, x + w - width)
  const dogY = above ? height - side - 3 : 3
  const top = clamp(cy - half - dogY, y, y + h - height)
  const layout: PetLayout = {
    direction: above ? 'above' : 'below',
    dog: { x: cx - half - left, y: dogY, width: side, height: side },
    ...(open
      ? { panel: { x: 6, y: above ? 5 : 3 + side + gap, width: width - 12, height: panelH } }
      : {}),
  }
  return {
    bounds: { x: left, y: top, width, height },
    center: { x: cx, y: top + dogY + half },
    layout,
  }
}

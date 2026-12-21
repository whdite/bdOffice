/** Only the shell reads this preference. Editor themes keep their existing contract. */
export const DESKTOP_PALETTES = ['ink', 'ocean', 'teal', 'iris', 'amber', 'rose', 'graphite'] as const
export type DesktopPalette = (typeof DESKTOP_PALETTES)[number]
export const DEFAULT_DESKTOP_PALETTE: DesktopPalette = 'ink'
export interface DesktopPresentation {
  palette: DesktopPalette
  version: string
  showRelease: boolean
}
export function isDesktopPalette(value: unknown): value is DesktopPalette {
  return typeof value === 'string' && DESKTOP_PALETTES.includes(value as DesktopPalette)
}

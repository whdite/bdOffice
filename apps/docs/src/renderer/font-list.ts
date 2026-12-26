import { eastAsianDefaults } from '@genoffice/docx-engine'
import type { Lang } from '@genoffice/i18n'
import { isEastAsianFaceName } from './text-layout/face-info'
import { probeHanFamily } from './text-layout/han-coverage'

/**
 * The suite-wide candidate lists live in @genoffice/ui so every app offers the
 * same fonts; this module re-exports them and keeps the docx-specific helpers.
 */
export {
  BUILTIN_FONT_FAMILIES,
  fontFamiliesFor,
  partitionFontFamilies,
  systemFamiliesBesidesCandidates,
} from '@genoffice/ui'

// Keep script selection consistent with line measurement. Known names
// and installed glyph coverage are both available before applying a mark.
export function isEastAsianFontName(name: string): boolean {
  return isEastAsianFaceName(name) || probeHanFamily(name)
}

/** Word's font box: an East Asian face fills every font slot, a Latin face only the Latin ones */
export const fontFamilyMarkAttrs = (name: string): Record<string, unknown> =>
  isEastAsianFontName(name)
    ? { font: name, fontAscii: name, eastAsiaFont: name, eaSlotEmpty: false }
    : { fontAscii: name }

/**
 * docDefaults w:eastAsia font for new blank documents, matching what Word
 * ships per market (zh → SimSun, ja → Yu Mincho, ko → Malgun Gothic,
 * zh-TW → PMingLiU). English and every other language return undefined —
 * like en-US Word, whose theme leaves the East Asian slot empty and lets
 * per-script substitution kick in only when CJK text actually appears.
 * New simplified Chinese documents also use 宋体 for the Latin slots.
 */
export function defaultEastAsiaFontFor(lang: Lang): string | undefined {
  return eastAsianDefaults(lang)?.eastAsiaFont
}

import { useEffect, useState } from 'react'
import { legacyChineseFamily } from '@genoffice/font-metrics/resolve'
import { fontSubstituteOf } from '../font-substitutes'
import { isWindowsPlatform, prefetchFaces, resolveDeclaredFace } from '../font-resolve'
import { isBundledFont, isFontAvailable } from '../text-layout/font-rules/availability'
import { cssFontFamily } from '../text-layout/font-rules/css-chains'
import { onFontAliasesChanged, resolveFontAliases } from '../system-fonts'

/** The font box stays editable. Only a user pick may change the OOXML name. */
export function displayFace(declared: string): { label: string; missing: boolean } {
  if (!declared) return { label: '', missing: false }
  const chosen = fontSubstituteOf(declared)
  if (chosen) return { label: chosen, missing: true }
  if (isFontAvailable(declared) || isBundledFont(declared))
    return { label: declared, missing: false }
  const legacy = isWindowsPlatform() && legacyChineseFamily(declared)
  const candidates = cssFontFamily(declared)
    .split(',')
    .slice(0, -1)
    .map((n) => n.replace(/['"]/g, '').trim())
  const loaded = candidates.find(
    (n) => !n.startsWith('GenOffice ') && !n.endsWith(' GO') && isFontAvailable(n),
  )
  const face = resolveDeclaredFace(declared)
  const label = loaded ?? (face?.substituted ? face.family : declared)
  if (
    legacy &&
    label.toLowerCase() === legacy.english.toLowerCase() &&
    /[\u3400-\u9fff]/.test(declared)
  )
    return { label: legacy.chinese, missing: true }
  return { label, missing: true }
}

export function useRibbonFace(
  name: string,
  east: string | null,
  latin: string | null,
  zh: boolean,
) {
  const [, refresh] = useState(0)
  useEffect(() => {
    const names = [...new Set([name, east, latin].filter((v): v is string => !!v))]
    if (!names.length) return
    let active = true
    const update = () => {
      if (active) refresh((n) => n + 1)
    }
    const unlisten = onFontAliasesChanged((changed) => {
      if (names.some((n) => changed.includes(n))) update()
    })
    const missing = names.filter((n) => !isBundledFont(n) && !isFontAvailable(n))
    if (missing.length)
      void Promise.all([prefetchFaces(missing), resolveFontAliases(missing)]).then(update, update)
    return () => {
      active = false
      unlisten()
    }
  }, [name, east, latin])
  const shown = displayFace(name)
  function describe(slot: string) {
    const actual = displayFace(slot)
    if (!actual.missing) return slot
    return actual.label === slot
      ? slot + (zh ? '（未安装）' : ' (unavailable)')
      : slot + ' → ' + actual.label
  }
  const detail =
    east && latin && east !== latin
      ? (zh ? '中文 ' : 'East Asian ') +
        describe(east) +
        (zh ? ' · 西文 ' : ' · Latin ') +
        describe(latin)
      : name
        ? describe(name)
        : ''
  return { ...shown, detail }
}

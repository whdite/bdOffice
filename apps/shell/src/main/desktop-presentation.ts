import { readAppSettings, writeAppSetting } from './app-settings'
import { isNewerBigDogVersion } from './bigdog-releases'
import {
  DEFAULT_DESKTOP_PALETTE,
  isDesktopPalette,
  type DesktopPresentation,
} from '../shared/desktop-presentation'

/** The local changelog belongs to the running binary, independent from
 * update availability, channel, remote release feeds and account status. */
export function desktopPresentation(path: string, version: string): DesktopPresentation {
  const saved = readAppSettings(path)
  const last = saved.lastSeenRelease
  const previous = typeof last === 'string' && /^\d+\.\d+\.\d+/.test(last) ? last : undefined
  return {
    palette: isDesktopPalette(saved.desktopPalette) ? saved.desktopPalette : DEFAULT_DESKTOP_PALETTE,
    version,
    showRelease:
      saved.onboardingSeen === true &&
      (!previous || isNewerBigDogVersion(version, previous, 'beta')),
  }
}
export function saveDesktopPalette(file: string, value: unknown) {
  if (!isDesktopPalette(value)) throw new Error('Unknown desktop palette')
  writeAppSetting(file, 'desktopPalette', value)
}
export function rememberRelease(file: string, version: string) {
  if (desktopPresentation(file, version).showRelease)
    writeAppSetting(file, 'lastSeenRelease', version)
}

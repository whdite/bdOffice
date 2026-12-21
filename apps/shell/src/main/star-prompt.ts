import { readAppSettings, writeAppSetting } from './app-settings'
import type { StarPromptAction, StarPromptShow } from '../shared/home-api'

export const STAR_PROMPT_KEY = 'starPrompt'
export const RESHOW_AFTER_MS = 3 * 24 * 60 * 60 * 1000

type StarPromptState = { lastShownAt?: number; resolved: boolean }

// Keep previous opt-outs and timestamps, without collecting document counts.
export function readStarPrompt(path: string): StarPromptState {
  const value = readAppSettings(path)[STAR_PROMPT_KEY]
  const raw = (value && typeof value === 'object' ? value : {}) as Record<string, unknown>
  const stamp = raw.lastShownAt
  return {
    lastShownAt:
      typeof stamp === 'number' && Number.isSafeInteger(stamp) && stamp >= 0 ? stamp : undefined,
    resolved: raw.resolved === true,
  }
}

// The main process serializes checks and records the display before replying.
// A reload or a second focus event must not claim the same time window.
export function claimStarPrompt(path: string, now = Date.now()): StarPromptShow {
  const state = readStarPrompt(path)
  if (state.resolved) return { show: false }
  if (state.lastShownAt !== undefined) {
    // If the clock was rolled back, restart the quiet period just once.
    const since = Math.min(now, state.lastShownAt)
    if (since !== state.lastShownAt) {
      writeAppSetting(path, STAR_PROMPT_KEY, { ...state, lastShownAt: since })
    }
    const retryAfterMs = since + RESHOW_AFTER_MS - now
    if (retryAfterMs > 0) return { show: false, retryAfterMs }
  }
  writeAppSetting(path, STAR_PROMPT_KEY, { lastShownAt: now, resolved: false })
  return { show: true, retryAfterMs: RESHOW_AFTER_MS }
}

export function setStarPromptPreference(path: string, action: StarPromptAction) {
  if (action !== 'never' && action !== 'remind') throw Error('Invalid star prompt preference')
  writeAppSetting(path, STAR_PROMPT_KEY, { ...readStarPrompt(path), resolved: action === 'never' })
}

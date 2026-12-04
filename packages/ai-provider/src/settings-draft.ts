import { isDeepStrictEqual as equal } from 'node:util'
import { defaultAiSettings, resolveAiSettings } from './providers'
import type { AiSettings } from './types'

const object = (v: unknown): v is Record<string, unknown> =>
  !!v && typeof v === 'object' && !Array.isArray(v)

/** Patch only fields the settings window edited. A changed key and its endpoint must stay together. */
export function mergeAiSettingsDraft(
  original: AiSettings,
  draft: AiSettings,
  stored: Partial<AiSettings>,
): AiSettings {
  function merge(base: unknown, next: unknown, current: unknown): unknown {
    if (equal(base, next)) return current
    if (equal(base, current) || equal(next, current)) return next
    if (!object(base) || !object(next) || !object(current)) return next
    if ('apiKey' in base) {
      const identity = (v: Record<string, unknown>) => [v.apiKey, v.baseUrl]
      if (!equal(identity(base), identity(current)) && !equal(identity(next), identity(current)))
        throw new Error('ai_connection_changed')
    }
    const result = { ...current }
    for (const key of new Set([...Object.keys(base), ...Object.keys(next)])) {
      if (equal(base[key], next[key])) continue
      const value = merge(base[key], next[key], current[key])
      if (value === undefined) delete result[key]
      else result[key] = value
    }
    return result
  }
  const clean = (v: Partial<AiSettings>) => resolveAiSettings(v, defaultAiSettings())
  return clean(merge(clean(original), clean(draft), clean(stored)) as AiSettings)
}

import { advertisedReasoning } from './reasoning'
import type { AiModelCatalog, AiProviderConfig, AiProviderId } from './types'

export const MODEL_CATALOG_TTL_MS = 15 * 60 * 1000
export const MAX_CATALOG_MODELS = 2000

export function hasChatApiConnection(
  provider: AiProviderId,
  config: AiProviderConfig | undefined,
): boolean {
  if (!config) return false
  return provider === 'custom'
    ? !!modelCatalogBaseUrl(config.baseUrl ?? '')
    : !!config.apiKey?.trim()
}

export function rememberManualModels(
  config: AiProviderConfig,
  meta: { models: string[]; defaultBaseUrl: string },
  candidates: string[],
): string[] {
  const listed = new Set([
    ...meta.models,
    ...(usableModelCatalog(config, meta.defaultBaseUrl)?.models ?? []),
  ])
  return normalizeModelIds(
    [...candidates.filter((id) => !listed.has(id)), ...(config.customModels ?? [])],
    100,
  )
}

export function isModelId(value: unknown): value is string {
  return (
    typeof value === 'string' &&
    /^[a-zA-Z0-9][a-zA-Z0-9._:/@+-]{0,255}$/u.test(value) &&
    !value.includes('://')
  )
}

export function normalizeModelIds(value: unknown, limit = MAX_CATALOG_MODELS): string[] {
  if (!Array.isArray(value)) return []
  return [...new Set(value.filter(isModelId))].slice(0, limit)
}

/** Do not accept URL-embedded credentials or query secrets in a persisted catalog. */
export function modelCatalogBaseUrl(value: string): string | undefined {
  try {
    const url = new URL(value.trim())
    if (
      !['https:', 'http:'].includes(url.protocol) ||
      url.username ||
      url.password ||
      url.search ||
      url.hash
    )
      return undefined
    return url.toString().replace(/\/+$/u, '')
  } catch {
    return undefined
  }
}

export function normalizeModelCatalog(value: unknown): AiModelCatalog | undefined {
  if (!value || typeof value !== 'object') return undefined
  const raw = value as Record<string, unknown>
  const baseUrl = typeof raw.baseUrl === 'string' && modelCatalogBaseUrl(raw.baseUrl)
  const models = normalizeModelIds(raw.models)
  if (
    !baseUrl ||
    !models.length ||
    typeof raw.fetchedAt !== 'number' ||
    !Number.isFinite(raw.fetchedAt) ||
    raw.fetchedAt <= 0
  )
    return undefined
  const limits =
    raw.outputLimits && typeof raw.outputLimits === 'object'
      ? (raw.outputLimits as Record<string, unknown>)
      : {}
  const outputLimits = Object.fromEntries(
    models.flatMap((id) => {
      const cap = limits[id]
      return typeof cap === 'number' && Number.isSafeInteger(cap) && cap > 0
        ? [[id, cap] as const]
        : []
    }),
  )
  const levels = raw.reasoningCatalog
  const reasoningCatalog = Object.fromEntries(
    models.flatMap((id) => {
      if (!levels || typeof levels !== 'object' || !Object.hasOwn(levels, id)) return []
      const item = advertisedReasoning({ reasoning: (levels as Record<string, unknown>)[id] })
      return item ? [[id, item] as const] : []
    }),
  )
  return {
    baseUrl,
    models,
    fetchedAt: raw.fetchedAt,
    ...(Object.keys(reasoningCatalog).length ? { reasoningCatalog } : {}),
    ...(Object.keys(outputLimits).length ? { outputLimits } : {}),
  }
}

export function usableModelCatalog(
  config: AiProviderConfig,
  defaultBaseUrl: string,
): AiModelCatalog | undefined {
  const catalog = normalizeModelCatalog(config.modelCatalog)
  return catalog?.baseUrl === modelCatalogBaseUrl(config.baseUrl?.trim() || defaultBaseUrl)
    ? catalog
    : undefined
}

/** Upstream replaces the old upstream list, but never the user's current/manual IDs. */
export function chatModelOptions(
  config: AiProviderConfig,
  meta: { models: string[]; defaultBaseUrl: string },
): string[] {
  const catalog = usableModelCatalog(config, meta.defaultBaseUrl)
  return normalizeModelIds(
    [
      config.model,
      ...normalizeModelIds(config.customModels, 100),
      ...(catalog ? catalog.models : meta.models),
    ],
    MAX_CATALOG_MODELS + 101,
  )
}

/** Keep manual choices available across refreshes without promoting the entire catalog. */
export function enabledModelIds(config: AiProviderConfig, available?: readonly string[]): string[] {
  const ids = normalizeModelIds(
    [config.model, ...(config.enabledModels ?? config.customModels ?? [])],
    MAX_CATALOG_MODELS + 101,
  )
  if (!available) return ids
  const choices = new Set(available)
  return ids.filter((id) => choices.has(id))
}

export function modelListPreferences(raw: Record<string, unknown>) {
  return {
    ...(Array.isArray(raw.enabledModels)
      ? { enabledModels: normalizeModelIds(raw.enabledModels, MAX_CATALOG_MODELS + 101) }
      : {}),
    ...(typeof raw.autoDiscoverModels === 'boolean'
      ? { autoDiscoverModels: raw.autoDiscoverModels }
      : {}),
  }
}

import { isReasoningLevel, type ReasoningCatalog } from './reasoning'
import type { CodexModelCatalog } from './types'

function object(value: unknown): Record<string, unknown> | undefined {
  return value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined
}

/** Shared official model/list parser; callers choose their own account/transport. */
export async function readCodexModelCatalog(
  request: (method: string, params: unknown) => Promise<unknown>,
): Promise<CodexModelCatalog> {
  const models: string[] = []
  const reasoningCatalog: ReasoningCatalog = Object.create(null)
  let defaultModel = ''
  let cursor: string | null = null
  const seen = new Set<string>()
  for (let page = 0; page < 10; page++) {
    const result = object(await request('model/list', { cursor, limit: 100, includeHidden: false }))
    if (!Array.isArray(result?.data)) throw new Error('Invalid Codex model catalog.')
    for (const item of result.data) {
      const entry = object(item)
      if (!entry || entry.hidden === true) continue
      const id =
        typeof entry.id === 'string' ? entry.id : typeof entry.model === 'string' ? entry.model : ''
      if (!id || id.length > 256 || models.includes(id)) continue
      models.push(id)
      if (Array.isArray(entry.supportedReasoningEfforts)) {
        const levels = [
          ...new Set(
            entry.supportedReasoningEfforts
              .map((row) => object(row)?.reasoningEffort ?? object(row)?.effort ?? row)
              .filter(isReasoningLevel),
          ),
        ]
        const defaultEffort = entry.defaultReasoningEffort
        reasoningCatalog[id] = {
          levels,
          ...(isReasoningLevel(defaultEffort) && levels.includes(defaultEffort)
            ? { defaultEffort }
            : {}),
        }
      }
      if (entry.isDefault === true) defaultModel = id
    }
    cursor = typeof result.nextCursor === 'string' ? result.nextCursor : null
    if (!cursor || seen.has(cursor)) break
    seen.add(cursor)
  }
  return {
    models,
    defaultModel: defaultModel || models[0] || '',
    ...(Object.keys(reasoningCatalog).length ? { reasoningCatalog } : {}),
  }
}

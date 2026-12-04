import { createHash } from 'node:crypto'
import { MODEL_CATALOG_TTL_MS, usableModelCatalog } from './model-catalog'
import { readAnthropicOutputLimit } from './model-discovery'
import type { AiProviderConfig } from './types'
import type { AiProtocol } from './registry'

const messageLimits = new Map<string, { tokens: number; expires: number }>()
// Messages requires a positive value. Gateways without model metadata can negotiate it on a validation rejection.
const MESSAGES_COMPAT_OUTPUT = 128_000

export async function resolveOutputCap(
  protocol: AiProtocol,
  baseUrl: string,
  config: AiProviderConfig,
  requested: number,
  signal: AbortSignal,
): Promise<number> {
  if (requested > 0) return requested
  const catalog = usableModelCatalog(config, baseUrl)
  const listed =
    catalog && Date.now() - catalog.fetchedAt < MODEL_CATALOG_TTL_MS
      ? catalog.outputLimits?.[config.model]
      : undefined
  if (typeof listed === 'number' && listed > 0) return listed
  if (protocol !== 'anthropic') return 0
  const key = capKey(baseUrl, config.model, config.apiKey)
  const known = messageLimits.get(key)
  if (known && known.expires > Date.now()) return known.tokens
  const declared = await readAnthropicOutputLimit(baseUrl, config.model, config.apiKey, signal)
  signal.throwIfAborted()
  const tokens = declared ?? MESSAGES_COMPAT_OUTPUT
  if (messageLimits.size >= 256) messageLimits.clear()
  messageLimits.set(key, { tokens, expires: Date.now() + (declared ? 3_600_000 : 60_000) })
  return tokens
}

const MODEL_CAPS = new Map<string, { ceiling?: number; required: boolean; expires: number }>()

const CAP_ERROR_PATTERN =
  /\bHTTP 4(00|22)\b[\s\S]*(max_?tokens|max_completion_tokens|max_?output_?tokens|output tokens|completion tokens)/i

// round like 8192 / 64000 / 128000, unlike model-name dates such as 2024
function looksLikeCeiling(n: number): boolean {
  return n >= 1024 && (n % 1024 === 0 || n % 1000 === 0)
}

// phrasing varies per vendor ("32768 > 8192, which is the maximum", "supports at most 16384",
// "valid range is [1, 8192]"): the largest round number below the request is the ceiling
export function parseOutputCapRejection(message: string, requested: number): number | null {
  if (!CAP_ERROR_PATTERN.test(message)) return null
  const exact =
    /(?:at most|up to|must be <=|maximum(?: allowed)?(?: value)?(?: is| of)?[:=]?)\s*([\d][\d,]*)|\b(\d[\d,]*)\s*,?\s*which is the maximum|\brange(?: is)?\s*\[\s*\d+\s*,\s*(\d[\d,]*)\s*\]/i.exec(
      message,
    )
  const n = Number(exact?.slice(1).find(Boolean)?.replace(/,/g, ''))
  if (Number.isSafeInteger(n) && n > 0 && n < requested) return n
  let best = 0
  for (const m of message.matchAll(/\d[\d,]*/g)) {
    const n = Number(m[0].replace(/,/g, ''))
    if (n < requested && looksLikeCeiling(n) && n > best) best = n
  }
  return best > 0 ? best : null
}

function capKey(baseUrl: string, model: string, credential: string): string {
  return createHash('sha256')
    .update(JSON.stringify([baseUrl, model, credential]))
    .digest('hex')
}

export function resetOutputCaps(): void {
  MODEL_CAPS.clear()
  messageLimits.clear()
}

// a 400 arrives before any delta reaches the caller, so the retry is invisible
export async function withOutputCapFallback<T>(
  baseUrl: string,
  model: string,
  requested: number,
  run: (maxTokens: number) => Promise<T>,
  responseError?: (result: T) => string | undefined,
  credential = '',
): Promise<T> {
  const key = capKey(baseUrl, model, credential)
  const cached = MODEL_CAPS.get(key)
  const known = cached && cached.expires > Date.now() ? cached : undefined
  const target = requested || (known?.required ? MESSAGES_COMPAT_OUTPUT : 0)
  const first = Math.min(target, known?.ceiling ?? target)
  let ceiling: number | null
  let rejection: string | undefined
  const retryAt = (message: string) => {
    if (
      first === 0 &&
      CAP_ERROR_PATTERN.test(message) &&
      /\brequired\b|must (?:be (?:set|specified|provided)|provide)/i.test(message)
    )
      return MESSAGES_COMPAT_OUTPUT
    return parseOutputCapRejection(message, first)
  }
  try {
    const result = await run(first)
    rejection = responseError?.(result)
    ceiling = rejection ? retryAt(rejection) : null
    if (ceiling === null) return result
  } catch (e) {
    rejection = e instanceof Error ? e.message : String(e)
    ceiling = retryAt(rejection)
    if (ceiling === null) throw e
  }
  if (MODEL_CAPS.size >= 256) MODEL_CAPS.clear()
  if (first === 0) {
    MODEL_CAPS.set(key, { required: true, expires: Date.now() + MODEL_CATALOG_TTL_MS })
    // A gateway can require a number and then report a smaller ceiling. Only pre-generation validation is retried.
    return withOutputCapFallback(baseUrl, model, ceiling, run, responseError, credential)
  }
  if (!/context (?:window|length)|remaining (?:context|tokens)/i.test(rejection ?? ''))
    MODEL_CAPS.set(key, {
      ceiling,
      required: known?.required ?? false,
      expires: Date.now() + MODEL_CATALOG_TTL_MS,
    })
  return run(ceiling)
}

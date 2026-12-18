import { aiFetch } from './fetch'
import { advertisedReasoning, type ReasoningCatalog } from './reasoning'
import { invalidApiKey } from './api-key'
import { imageProviderMeta } from './image-providers'
import { getProviderAdapter } from './registry'
import { MAX_CATALOG_MODELS, isModelId, modelCatalogBaseUrl } from './model-catalog'
import type { AiModelListErrorCode, AiModelListRequest, AiModelListResponse } from './types'

const TIMEOUT_MS = 15_000
const MAX_RESPONSE_BYTES = 4 * 1024 * 1024
const MAX_PAGES = 20
type FetchLike = (url: string, init: RequestInit) => Promise<Response>

class DiscoveryError extends Error {
  constructor(
    readonly code: AiModelListErrorCode,
    readonly status?: number,
  ) {
    super(code)
  }
}

function record(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : {}
}

/** Model list APIs may also expose embeddings, speech, and image-only models. */
function supportsChat(value: unknown, now: number): boolean {
  const row = record(value)
  const id = String(row.id ?? row.name ?? '').replace(/^models\//u, '')
  if (!isModelId(id)) return false
  const shutdown = typeof row.shutdown_date === 'string' ? Date.parse(row.shutdown_date) : NaN
  if (shutdown <= now) return false
  if (
    Array.isArray(row.supportedGenerationMethods) &&
    !row.supportedGenerationMethods.includes('generateContent')
  )
    return false
  if (record(row.capabilities).completion_chat === false) return false
  const output = record(row.architecture).output_modalities
  if (Array.isArray(output) && !output.includes('text')) return false
  const name = id.split('/').at(-1)!
  return (
    !/^(?:text-embedding|embedding|bge-|rerank|whisper|tts-|gpt-image|dall-e|imagen|veo-|sora|doubao-seedream|qwen-image|stable-diffusion|flux[.-]|gpt-audio|gpt-realtime|omni-moderation)/iu.test(
      name,
    ) && !/^gemini-.*(?:image|tts|audio)/iu.test(name)
  )
}

function imageSupport(
  id: string,
  row: Record<string, unknown>,
  provider: string,
): 'yes' | 'unknown' | undefined {
  const name = id.split('/').at(-1)!.toLowerCase()
  const methods = row.supportedGenerationMethods
  if (
    Array.isArray(methods) &&
    !methods.includes('generateContent') &&
    !(name.startsWith('imagen-') && methods.includes('predict'))
  )
    return
  if (provider === 'qwen' && /^wan[0-9.-]/.test(name)) return // separate asynchronous API
  const capabilities = record(row.capabilities)
  const generation =
    capabilities.image_generation ?? capabilities.text_to_image ?? capabilities.imageGeneration
  if (
    generation === false ||
    (generation !== true && /(?:^|[-_])(?:inpaint|outpaint|upscaler?|edit)(?:$|[-_])/.test(name))
  )
    return
  const output =
    record(row.architecture).output_modalities ??
    record(row.modalities).output_modalities ??
    row.output_modalities ??
    row.outputModalities
  if (Array.isArray(output))
    return output.some((x) => String(x).toLowerCase() === 'image') ? 'yes' : undefined
  if (
    generation === true ||
    ['text-to-image', 'image_generation'].includes(String(row.task ?? row.type))
  )
    return 'yes'
  if (
    /^(?:gpt-image|chatgpt-image|dall-e|imagen-|gemini-.*image|doubao-seedream|seedream|qwen-image|grok-imagine-image|flux[.-]|stable-diffusion|cogview|image-0)/i.test(
      name,
    )
  )
    return 'yes'
  if (
    provider === 'custom' &&
    !/^(?:gpt-|o[1-9](?:-|$)|gemini-|qwen|deepseek|claude|text-|embedding|bge-|rerank|tts-|whisper|sora|veo-|llama|glm-|vision)/i.test(
      name,
    )
  )
    return 'unknown'
}

async function readJson(response: Response, signal: AbortSignal): Promise<unknown> {
  if (Number(response.headers.get('content-length')) > MAX_RESPONSE_BYTES) {
    await response.body?.cancel().catch(() => {})
    throw new DiscoveryError('too_large')
  }
  if (!response.body) throw new DiscoveryError('invalid_response')
  const reader = response.body.getReader()
  let size = 0
  let text = ''
  const decoder = new TextDecoder()
  const cancel = () => {
    void reader.cancel().catch(() => {})
  }
  signal.addEventListener('abort', cancel, { once: true })
  try {
    while (true) {
      signal.throwIfAborted()
      const chunk = await reader.read()
      if (chunk.done) break
      size += chunk.value.byteLength
      if (size > MAX_RESPONSE_BYTES) throw new DiscoveryError('too_large')
      text += decoder.decode(chunk.value, { stream: true })
    }
    signal.throwIfAborted()
    return JSON.parse(text + decoder.decode()) as unknown
  } catch (error) {
    cancel()
    if (error instanceof DiscoveryError || signal.aborted) throw error
    throw new DiscoveryError('invalid_response')
  } finally {
    signal.removeEventListener('abort', cancel)
    reader.releaseLock()
  }
}

/** Some Messages-compatible endpoints require a numeric budget but omit it from model lists. */
export async function readAnthropicOutputLimit(
  baseUrl: string,
  model: string,
  apiKey: string,
  signal: AbortSignal,
): Promise<number | undefined> {
  const origin = modelCatalogBaseUrl(baseUrl)
  if (!origin || !isModelId(model)) return undefined
  const bounded = AbortSignal.any([signal, AbortSignal.timeout(3000)])
  try {
    const response = await aiFetch(
      `${origin}${origin.endsWith('/v1') ? '' : '/v1'}/models/${encodeURIComponent(model)}`,
      {
        method: 'GET',
        redirect: 'manual',
        signal: bounded,
        headers: {
          'x-api-key': apiKey,
          'anthropic-version': '2023-06-01',
          'anthropic-dangerous-direct-browser-access': 'true',
        },
      },
    )
    if (!response.ok) {
      await response.body?.cancel().catch(() => {})
      return undefined
    }
    const data = record(await readJson(response, bounded))
    return typeof data.max_tokens === 'number' &&
      Number.isSafeInteger(data.max_tokens) &&
      data.max_tokens > 0
      ? data.max_tokens
      : undefined
  } catch {
    signal.throwIfAborted()
    return undefined
  }
}

/** Read only the configured vendor's structured discovery endpoint. Never follows redirects. */
export async function listModelsForProvider(
  request: AiModelListRequest,
  options: { signal?: AbortSignal; fetch?: FetchLike; timeoutMs?: number; now?: () => number } = {},
): Promise<AiModelListResponse> {
  let timedOut = false
  const controller = new AbortController()
  const abort = () => controller.abort()
  const timer = setTimeout(() => {
    timedOut = true
    controller.abort()
  }, options.timeoutMs ?? TIMEOUT_MS)
  options.signal?.addEventListener('abort', abort, { once: true })
  if (options.signal?.aborted) controller.abort()
  try {
    controller.signal.throwIfAborted()
    if (
      !request ||
      typeof request.provider !== 'string' ||
      typeof request.config?.apiKey !== 'string' ||
      request.config.apiKey.length > 8192 ||
      (request.config.baseUrl !== undefined && typeof request.config.baseUrl !== 'string')
    ) {
      throw new DiscoveryError('invalid_request')
    }
    if (
      request.capability !== undefined &&
      request.capability !== 'image' &&
      request.capability !== 'chat'
    )
      throw new DiscoveryError('invalid_request')
    const image = request.capability === 'image'
    const imageMeta = image ? imageProviderMeta(request.provider) : undefined
    if (image && !imageMeta) throw new DiscoveryError('unsupported_provider')
    const apiKey = request.config.apiKey.trim()
    if (invalidApiKey(apiKey)) throw new DiscoveryError('invalid_key')
    if (!apiKey && request.provider !== 'custom') throw new DiscoveryError('missing_key')
    let endpoint
    if (imageMeta) {
      endpoint = {
        baseUrl: request.config.baseUrl?.trim() || imageMeta.defaultBaseUrl,
        protocol:
          imageMeta.id === 'gemini' ? 'gemini' : imageMeta.id === 'qwen' ? 'dashscope' : 'openai',
      }
    } else {
      let adapter
      try {
        adapter = getProviderAdapter(request.provider)
      } catch {
        throw new DiscoveryError('unsupported_provider')
      }
      try {
        endpoint = adapter.resolveEndpoint({ ...request.config, apiKey, model: '' })
      } catch {
        throw new DiscoveryError('invalid_base_url')
      }
    }
    const baseUrl = modelCatalogBaseUrl(endpoint.baseUrl)
    if (!baseUrl) throw new DiscoveryError('invalid_base_url')
    const url = new URL(
      `${baseUrl}${endpoint.protocol === 'anthropic' && !baseUrl.endsWith('/v1') ? '/v1' : ''}/models`,
    )
    const headers: Record<string, string> = { Accept: 'application/json' }
    if (endpoint.protocol === 'anthropic') {
      headers['x-api-key'] = apiKey
      headers['anthropic-version'] = '2023-06-01'
      url.searchParams.set('limit', '1000')
    } else if (endpoint.protocol === 'gemini') {
      headers['x-goog-api-key'] = apiKey
      url.searchParams.set('pageSize', '1000')
    } else if (apiKey) headers.Authorization = `Bearer ${apiKey}`
    if (endpoint.protocol === 'dashscope') {
      url.searchParams.set('page_size', '100')
      url.searchParams.set('page_no', '1')
    }
    const models = new Set<string>()
    const reasoningCatalog: ReasoningCatalog = Object.create(null)
    const outputLimits = new Map<string, number>()
    const unclassified = new Set<string>()
    let received = 0
    const cursors = new Set<string>()
    const now = options.now?.() ?? Date.now()
    for (let page = 0; page < MAX_PAGES; page++) {
      controller.signal.throwIfAborted()
      const response = await (options.fetch ?? aiFetch)(url.toString(), {
        method: 'GET',
        headers,
        signal: controller.signal,
        redirect: 'manual',
      })
      if (!response.ok) {
        await response.body?.cancel().catch(() => {})
        const code =
          response.status === 401 || response.status === 403
            ? 'unauthorized'
            : response.status === 404 || response.status === 405
              ? 'unsupported_endpoint'
              : response.status === 429
                ? 'rate_limited'
                : 'upstream_error'
        throw new DiscoveryError(code, response.status)
      }
      const raw = await readJson(response, controller.signal)
      const payload = record(raw)
      const native = endpoint.protocol === 'dashscope' ? record(payload.output) : {}
      const rows =
        endpoint.protocol === 'gemini'
          ? payload.models
          : (native.models ?? (Array.isArray(raw) ? raw : payload.data))
      if (!Array.isArray(rows)) throw new DiscoveryError('invalid_response')
      if (rows.length > MAX_CATALOG_MODELS) throw new DiscoveryError('too_large')
      for (const value of rows) {
        const row = record(value)
        const id = String(row.id ?? row.model ?? row.name ?? '').replace(/^models\//u, '')
        if (!isModelId(id) || id === apiKey) continue
        if (image) {
          if (typeof row.shutdown_date === 'string' && Date.parse(row.shutdown_date) <= now)
            continue
          const support = imageSupport(id, row, request.provider)
          if (support === 'unknown') unclassified.add(id)
          if (support !== 'yes') continue
        } else if (!supportsChat(value, now)) continue
        models.add(id)
        if (!image) {
          const reasoning = advertisedReasoning(row)
          if (reasoning) reasoningCatalog[id] = reasoning
          const cap =
            row.outputTokenLimit ??
            row.max_output_tokens ??
            record(row.top_provider).max_completion_tokens ??
            (endpoint.protocol === 'anthropic' ? row.max_tokens : undefined)
          if (typeof cap === 'number' && Number.isSafeInteger(cap) && cap > 0)
            outputLimits.set(id, cap)
        }
        if (models.size > MAX_CATALOG_MODELS) throw new DiscoveryError('too_large')
      }
      received += rows.length
      if (received > MAX_CATALOG_MODELS) throw new DiscoveryError('too_large')
      if (typeof native.total === 'number' && received < native.total) {
        if (!rows.length) throw new DiscoveryError('invalid_response')
        url.searchParams.set('page_no', String(page + 2))
        continue
      }
      const next =
        endpoint.protocol === 'gemini'
          ? payload.nextPageToken
          : payload.has_more === true
            ? payload.last_id
            : undefined
      if (next === undefined || next === null || next === '') {
        if (payload.has_more === true) throw new DiscoveryError('invalid_response')
        const ids = [...(models.size ? models : unclassified)].sort()
        if (!ids.length) throw new DiscoveryError('empty_list')
        const suggestedModel =
          image && models.size
            ? models.has(imageMeta!.defaultModel)
              ? imageMeta!.defaultModel
              : ids[0]
            : undefined
        return {
          ok: true,
          catalog: {
            baseUrl,
            models: ids,
            fetchedAt: now,
            ...(Object.keys(reasoningCatalog).length ? { reasoningCatalog } : {}),
            ...(outputLimits.size ? { outputLimits: Object.fromEntries(outputLimits) } : {}),
          },
          ...(suggestedModel ? { suggestedModel } : {}),
        }
      }
      if (typeof next !== 'string' || next.length > 2048 || cursors.has(next)) {
        throw new DiscoveryError('invalid_response')
      }
      cursors.add(next)
      url.searchParams.set(
        endpoint.protocol === 'gemini'
          ? 'pageToken'
          : endpoint.protocol === 'anthropic'
            ? 'after_id'
            : 'after',
        next,
      )
    }
    throw new DiscoveryError('too_large')
  } catch (error) {
    // Never return upstream text, URLs, headers, or exception messages to the renderer.
    if (controller.signal.aborted)
      return { ok: false, errorCode: timedOut ? 'timeout' : 'cancelled' }
    return error instanceof DiscoveryError
      ? { ok: false, errorCode: error.code, ...(error.status ? { status: error.status } : {}) }
      : { ok: false, errorCode: 'network' }
  } finally {
    clearTimeout(timer)
    options.signal?.removeEventListener('abort', abort)
  }
}

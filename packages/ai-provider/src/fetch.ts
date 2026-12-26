/**
 * In Electron main processes AI requests run on Node's fetch (undici), which
 * connects directly instead of going through Chromium's network stack. Under
 * VPN/tun setups those direct connections can get reset (ECONNRESET) while
 * Chromium traffic, including renderer fetches, works fine. Main processes
 * inject Electron's net.fetch here as a rescue path: when the primary fetch
 * fails at the network layer, the request is retried once over the Chromium
 * stack. Renderers never inject one (their fetch already is Chromium's).
 */

import { INVALID_API_KEY } from './api-key'
type FetchLike = (url: string, init?: RequestInit) => Promise<Response>

let rescueFetch: FetchLike | null = null
// Only a connection failure followed by a successful response can warm this route.
// No headers, credentials, paths or request payloads are retained.
const rescueOrigins = new Map<string, number>()
const RESCUE_TTL_MS = 5 * 60_000
function chatOrigin(url: string, init: RequestInit) {
  if (typeof init.body !== 'string' || init.method?.toUpperCase() !== 'POST') return
  try {
    const parsed = new URL(url)
    if (
      parsed.protocol === 'https:' &&
      /\/(chat\/completions|responses|messages)\/?$/.test(parsed.pathname)
    )
      return parsed.origin
  } catch {
    /* Let fetch report an invalid URL. */
  }
}

export function setRescueFetch(fn: FetchLike | null): void {
  rescueOrigins.clear()
  rescueFetch = fn
}

/**
 * Node's fetch announces itself as a bare `node`, which gateways that watch
 * for anonymous automation treat as abusive traffic (OpenCode Go requires
 * clients to identify themselves and flags "broad" user agents). Main
 * processes refine the default with the app version.
 */
export const AI_DEFAULT_USER_AGENT = 'BigDogOffice'

let userAgent = AI_DEFAULT_USER_AGENT

export function setAiUserAgent(ua: string): void {
  userAgent = ua || AI_DEFAULT_USER_AGENT
}

/** protocols pass plain header records; keep that shape so callers can read the request back */
function withUserAgent(init: RequestInit): RequestInit {
  const given = init.headers
  const headers: Record<string, string> = {}
  if (given instanceof Headers) given.forEach((value, name) => (headers[name] = value))
  else if (Array.isArray(given)) for (const [name, value] of given) headers[name] = value
  else Object.assign(headers, given)
  if (!Object.keys(headers).some((name) => name.toLowerCase() === 'user-agent')) {
    headers['User-Agent'] = userAgent
  }
  return { ...init, headers }
}

/**
 * A 403 with an HTML body is an edge block page (bot management, WAF), not an API
 * answer. Those edges score the Node network stack's TLS fingerprint differently
 * from Chromium's, so the rescue fetch (Electron net.fetch) often gets through.
 */
function isBlockPage(response: Response): boolean {
  return (
    response.status === 403 && (response.headers.get('content-type') || '').includes('text/html')
  )
}

export function failedBeforeConnect(error: unknown): boolean {
  const cause =
    (error as { cause?: { code?: string }; code?: string })?.cause ??
    (error as { code?: string } | undefined)
  return [
    'ENOTFOUND',
    'EAI_AGAIN',
    'ECONNREFUSED',
    'ENETUNREACH',
    'EHOSTUNREACH',
    'UND_ERR_CONNECT_TIMEOUT',
  ].includes(cause?.code ?? '')
}

export async function aiFetch(
  url: string,
  rawInit: RequestInit,
  options: { replay?: boolean } = {},
): Promise<Response> {
  const init = withUserAgent(rawInit)
  for (const [name, value] of Object.entries(init.headers as Record<string, string>)) {
    if (
      /^(?:authorization|x-api-key|x-goog-api-key|api-key)$/i.test(name) &&
      /[^\x20-\x7e]/u.test(value)
    )
      throw new TypeError(INVALID_API_KEY)
  }
  const signal = init.signal as AbortSignal | null | undefined
  const route = chatOrigin(url, init)
  const rescue = rescueFetch
  let usedRescue = false
  if (route && rescue && !signal?.aborted && (rescueOrigins.get(route) ?? 0) > Date.now()) {
    usedRescue = true
    try {
      const response = await rescue(url, init)
      if (!response.ok) rescueOrigins.delete(route)
      return response
    } catch (error) {
      rescueOrigins.delete(route)
      // A paid request may have reached the upstream. Never replay an ambiguous failure.
      if (signal?.aborted || !failedBeforeConnect(error)) throw error
    }
  }
  let response: Response
  try {
    response = await fetch(url, init)
  } catch (primaryError) {
    if (
      usedRescue ||
      !rescue ||
      (options.replay === false && !failedBeforeConnect(primaryError)) ||
      signal?.aborted
    )
      throw primaryError
    console.warn('[ai-provider] fetch failed, retrying via rescue fetch:', String(primaryError))
    try {
      const response = await rescue(url, init)
      if (
        route &&
        rescue === rescueFetch &&
        failedBeforeConnect(primaryError) &&
        response.ok &&
        !signal?.aborted
      ) {
        if (rescueOrigins.size >= 16) rescueOrigins.delete(rescueOrigins.keys().next().value!)
        rescueOrigins.set(route, Date.now() + RESCUE_TTL_MS)
      }
      return response
    } catch (rescueError) {
      if (options.replay === false) throw rescueError
      throw primaryError
    }
  }
  const resendable = init.body == null || typeof init.body === 'string'
  if (!usedRescue && rescueFetch && resendable && !signal?.aborted && isBlockPage(response)) {
    console.warn(
      '[ai-provider] 403 block page from',
      new URL(url).host,
      '- retrying via rescue fetch',
    )
    try {
      const rescued = await rescueFetch(url, init)
      if (!isBlockPage(rescued)) return rescued
    } catch {
      // fall through to the primary response
    }
  }
  return response
}

import { compatibleReasoning } from './reasoning'
import { chatAnthropic } from './protocols/anthropic'
import { chatGemini } from './protocols/gemini'
import { chatOpenAiCompatible } from './protocols/openai-compatible'
import { chatOpenAiResponses } from './protocols/openai-responses'
import { bindModelEffort, getProviderAdapter } from './registry'
import { resolveOutputCap, withOutputCapFallback } from './output-cap'
import { recordModelUsage } from './model-usage'
import type { AiChatResponse, AiProviderConfig, AiProviderId } from './types'
import { AI_CHAT_RESPONSE_TIMEOUT_MS, createStreamWatchdog } from './watchdog'

/** route a one-shot (non-streaming, non-tool-calling) chat call by provider id */
export async function chatForProvider(
  provider: AiProviderId,
  config: AiProviderConfig,
  system: string,
  user: string,
  signal?: AbortSignal,
  maxTokens = 0,
): Promise<AiChatResponse> {
  // non-streaming: the server generates the full answer before the headers arrive,
  // so the connect phase gets the long budget; the body read then gets the idle budget
  const wd = createStreamWatchdog(signal, AI_CHAT_RESPONSE_TIMEOUT_MS)
  const result = await wd.guard<AiChatResponse>(async () => {
    let endpoint
    try {
      endpoint = getProviderAdapter(provider).resolveEndpoint(config)
    } catch (e) {
      // config errors (unknown provider, missing base URL) report as a failed reply, not a rejection
      return Promise.resolve({
        ok: false as const,
        error: e instanceof Error ? e.message : String(e),
      })
    }
    // Preferences are keyed by the UI model, before endpoint aliasing.
    config = bindModelEffort(provider, config)
    const override = compatibleReasoning(provider, config)
    const bodyExtras = override ? { ...endpoint.bodyExtras, ...override } : endpoint.bodyExtras
    if (endpoint.model) config = { ...config, model: endpoint.model }
    const budget =
      maxTokens > 0
        ? maxTokens
        : await resolveOutputCap(endpoint.protocol, endpoint.baseUrl, config, 0, wd.signal)
    return withOutputCapFallback(
      endpoint.baseUrl,
      config.model,
      budget,
      (cap) => {
        switch (endpoint.protocol) {
          case 'openai-responses':
            return chatOpenAiResponses(wd, endpoint.baseUrl, config, system, user, cap)
          case 'anthropic':
            return chatAnthropic(wd, config, system, user, endpoint.baseUrl, cap)
          case 'gemini':
            return chatGemini(
              wd,
              config,
              system,
              user,
              endpoint.baseUrl,
              {
                omitTemperature: endpoint.omitTemperature,
              },
              cap,
            )
          case 'openai-compatible':
            return chatOpenAiCompatible(
              wd,
              endpoint.baseUrl,
              config,
              system,
              user,
              {
                omitTemperature: endpoint.omitTemperature,
                instructionRole: endpoint.instructionRole,
                useMaxCompletionTokens: endpoint.useMaxCompletionTokens,
                bodyExtras,
              },
              cap,
            )
        }
      },
      (answer) => (answer.ok ? undefined : answer.error),
      config.apiKey,
    )
  })
  if (result.ok || result.usage)
    recordModelUsage({ source: 'api', provider, model: config.model, usage: result.usage })
  return result
}

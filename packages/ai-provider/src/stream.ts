import { compatibleReasoning } from './reasoning'
import type { AgentMessage, AgentTokenUsage, AgentToolDef } from '@genoffice/agent-core'
import { modelUsageRecordingEnabled, recordModelUsage } from './model-usage'
import { resolveOutputCap, withOutputCapFallback } from './output-cap'
import { streamAnthropic } from './protocols/anthropic'
import { streamGemini } from './protocols/gemini'
import { streamOpenAiCompatible } from './protocols/openai-compatible'
import { streamOpenAiResponses } from './protocols/openai-responses'
import type { StreamCallbacks } from './protocols/shared'
import { bindModelEffort, getProviderAdapter, type AiProtocol } from './registry'
import type { AiProviderConfig, AiProviderId } from './types'

export { streamAnthropic } from './protocols/anthropic'
export { streamGemini } from './protocols/gemini'
export { streamOpenAiCompatible } from './protocols/openai-compatible'
export { AiCreditsError, sseLines } from './protocols/shared'
export type { StreamCallbacks } from './protocols/shared'

/** route a streaming, tool-calling-capable turn by provider id */
export async function streamForProvider(
  provider: AiProviderId,
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
): Promise<void> {
  const endpoint = getProviderAdapter(provider).resolveEndpoint(config)
  const { baseUrl } = endpoint
  // Preferences are keyed by the UI model, before endpoint aliasing.
  config = bindModelEffort(provider, config)
  const override = compatibleReasoning(provider, config)
  const bodyExtras = override ? { ...endpoint.bodyExtras, ...override } : endpoint.bodyExtras
  if (endpoint.model) config = { ...config, model: endpoint.model }
  let usage: AgentTokenUsage | undefined
  const metered: StreamCallbacks = {
    ...cb,
    onUsage(value) {
      usage = value
      cb.onUsage?.(value)
    },
  }
  const protocol: Exclude<AiProtocol, 'codex-app-server'> = endpoint.protocol
  let completed = false
  try {
    const requested =
      maxTokens > 0
        ? maxTokens
        : await resolveOutputCap(protocol, baseUrl, config, maxTokens, cb.signal)
    await withOutputCapFallback(
      baseUrl,
      config.model,
      requested,
      (cap) => {
        switch (protocol) {
          case 'anthropic':
            return streamAnthropic(config, system, messages, tools, cap, metered, baseUrl)
          case 'gemini':
            return streamGemini(config, system, messages, tools, cap, metered, baseUrl, {
              omitTemperature: endpoint.omitTemperature,
            })
          case 'openai-compatible':
            return streamOpenAiCompatible(baseUrl, config, system, messages, tools, cap, metered, {
              omitTemperature: endpoint.omitTemperature,
              instructionRole: endpoint.instructionRole,
              useMaxCompletionTokens: endpoint.useMaxCompletionTokens,
              requestUsage: modelUsageRecordingEnabled(),
              bodyExtras,
            })
          case 'openai-responses':
            return streamOpenAiResponses(baseUrl, config, system, messages, tools, cap, metered)
        }
      },
      undefined,
      config.apiKey,
    )
    completed = !cb.signal.aborted
  } finally {
    if (completed || usage)
      recordModelUsage({ source: 'api', provider, model: config.model, usage })
  }
}

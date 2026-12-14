/**
 * The absence of a preference always preserves the provider's original wire
 * settings. In particular, "auto" and an explicit "none" are different.
 * Extra Codex levels are only valid when advertised by the local account.
 */
export const REASONING_LEVELS = [
  'none',
  'minimal',
  'low',
  'medium',
  'high',
  'xhigh',
  'max',
  'ultra',
  'persistent',
] as const
export type ReasoningLevel = (typeof REASONING_LEVELS)[number]
export type EffortPreference = ReasoningLevel | 'auto'
export type EffortMap = Record<string, ReasoningLevel>
export type ReasoningCatalog = Record<
  string,
  { levels: ReasoningLevel[]; defaultEffort?: ReasoningLevel }
>
export interface ModelPreference {
  model: string
  reasoningEfforts?: EffortMap | undefined
}

export function isReasoningLevel(value: unknown): value is ReasoningLevel {
  return typeof value === 'string' && REASONING_LEVELS.some((level) => level === value)
}
function modelKey(key: string) {
  return (
    key.length > 0 &&
    key.length <= 256 &&
    key === key.trim() &&
    !Array.from(key).some((character) => character.charCodeAt(0) < 32) &&
    !['__proto__', 'constructor', 'prototype'].includes(key)
  )
}
export function normalizeEfforts(value: unknown): EffortMap | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return
  const entries = Object.entries(value)
    .filter(([key, effort]) => modelKey(key) && isReasoningLevel(effort))
    .slice(-100)
  if (entries.length) return Object.fromEntries(entries)
}
export function effortFor(config: ModelPreference): EffortPreference {
  const value = config.reasoningEfforts?.[config.model]
  return isReasoningLevel(value) ? value : 'auto'
}
export function setModelEffort(
  config: ModelPreference,
  effort: EffortPreference,
): EffortMap | undefined {
  if (!modelKey(config.model) || (effort !== 'auto' && !isReasoningLevel(effort)))
    throw new Error('Invalid model effort.')
  const next = { ...config.reasoningEfforts }
  delete next[config.model]
  if (effort !== 'auto') next[config.model] = effort
  return normalizeEfforts(next)
}
const basic: ReasoningLevel[] = ['low', 'medium', 'high']
/** Conservative protocol-specific fallback. Do not infer new capabilities
 * from an arbitrary model name or silently increase a chosen budget. */
export function apiEfforts(provider: string, model: string): ReasoningLevel[] {
  const id = model.trim().toLowerCase().split('/').at(-1) ?? ''
  if (!id) return []
  if (['opencode-zen', 'opencode-go'].includes(provider) && id.startsWith('claude-'))
    return apiEfforts('anthropic', model)
  if (provider === 'opencode-zen' && id.startsWith('gemini-')) return apiEfforts('gemini', model)
  if (provider === 'deepseek' && /^deep-?seek-(?:v4(?:[.-]|$)|flash(?:-|$))/.test(id))
    return ['none', 'low', 'high', 'max']
  if (provider === 'anthropic') {
    if (/^claude-(?:opus-4-?[78]|opus-5|(?:mythos|fable)-5|sonnet-5|haiku-5-?5)/.test(id))
      return [...basic, 'xhigh', 'max']
    if (/^claude-(?:opus-4-?6|sonnet-4-?6|mythos-preview)/.test(id)) return [...basic, 'max']
    if (/^claude-opus-4-?5/.test(id)) return [...basic]
    return []
  }
  if (provider === 'gemini') {
    if (!/^gemini-3/.test(id) || /image|audio|live/.test(id)) return []
    if (/^gemini-3-pro/.test(id)) return ['low', 'high']
    if (/^gemini-3(?:\.[0-6])?-flash/.test(id)) return ['minimal', ...basic]
    return [...basic]
  }
  if (
    ![
      'openai',
      'codex',
      'custom',
      'openrouter',
      'requesty',
      'opper',
      'opencode-zen',
      'opencode-go',
    ].includes(provider)
  )
    return []
  if (/^gpt-6(?:\.\d+)?-(?:astra|luna|sol|terra)/.test(id)) return [...basic, 'xhigh', 'max']
  if (/^gpt-5.*-pro(?:-|$)/.test(id))
    return /^gpt-5\.[2-9]/.test(id) ? ['medium', 'high', 'xhigh'] : ['high']
  if (/^gpt-5(?:\.[2-9])(?:-|$)/.test(id))
    return id.includes('codex') ? [...basic, 'xhigh'] : ['none', ...basic, 'xhigh']
  if (/^gpt-5\.1(?:-|$)/.test(id)) return id.includes('codex') ? [...basic] : ['none', ...basic]
  if (/^gpt-5(?:-|$)/.test(id) && !id.includes('chat'))
    return id.includes('codex') ? [...basic] : ['minimal', ...basic]
  if (/^(o1|o3|o4)(?:-|$)/.test(id) && !/(preview|pro|o1-mini)/.test(id)) return [...basic]
  return []
}

export function accountEfforts(model: string, catalog?: ReasoningCatalog): ReasoningLevel[] {
  const actual = catalog?.[model]
  return actual?.levels ?? apiEfforts('codex', model)
}
export function effectiveReasoning(
  config: ModelPreference,
  options: readonly ReasoningLevel[],
): ReasoningLevel | undefined {
  const value = effortFor(config)
  return value !== 'auto' && options.includes(value) ? value : undefined
}

export function compatibleReasoning(
  provider: string,
  config: ModelPreference,
): Record<string, unknown> | undefined {
  const effort = effectiveReasoning(config, apiEfforts(provider, config.model))
  if (!effort) return
  if (provider === 'deepseek')
    return effort === 'none'
      ? { thinking: { type: 'disabled' } }
      : { thinking: { type: 'enabled' }, reasoning_effort: effort }
  return { reasoning_effort: effort }
}
export function protocolReasoning(
  protocol: 'responses' | 'anthropic' | 'gemini',
  config: ModelPreference,
) {
  const effort = effectiveReasoning(
    config,
    apiEfforts(protocol === 'responses' ? 'openai' : protocol, config.model),
  )
  if (!effort) return {}
  if (protocol === 'responses') return { reasoning: { effort } }
  if (protocol === 'anthropic') return { output_config: { effort } }
  return { thinkingConfig: { thinkingLevel: effort.toUpperCase() } }
}

export interface AccountEffortInfo {
  model: string
  levels: ReasoningLevel[]
  value: EffortPreference
  defaultEffort?: ReasoningLevel
}
export interface AccountEffortBridge {
  accountEffort(update?: {
    model: string
    effort: EffortPreference
  }): Promise<AccountEffortInfo | null>
}

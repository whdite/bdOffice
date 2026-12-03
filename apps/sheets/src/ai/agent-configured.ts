import type { AiSettings } from '@genoffice/ai-provider/browser'
import { isOfflinePrompt } from './deterministic-planner'

/** A desktop account authenticates outside the API-key form. */
export function agentConfigured(settings: AiSettings | null | undefined): boolean {
  if (!settings) return false
  if (settings.accountProvider) return true
  const config = settings.providers[settings.provider]
  return !!config?.model && !!config.apiKey
}

/**
 * Where a sent message goes. An incomplete setup (no key, no model) keeps the
 * offline planner for the three commands it understands; anything else runs
 * the agent path so the main process answers with the actual reason instead
 * of the planner's syntax hint (genoffice#2967).
 */
export function sendRoute(
  settings: AiSettings | null | undefined,
  instruction: string,
): 'agent' | 'offline' {
  if (agentConfigured(settings)) return 'agent'
  return settings && !isOfflinePrompt(instruction) ? 'agent' : 'offline'
}

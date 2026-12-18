import {
  AI_PROVIDERS,
  enabledModelIds,
  chatModelOptions,
  providerDefaultBaseUrl,
  rememberManualModels,
  hasChatApiConnection,
  type AiSettings,
} from '@genoffice/ai-provider/browser'
import { accountModelIds, isRuntimeModelSelection } from '../../shared/runtime-provider-api'
import type { RuntimeProviderManager } from './manager'

interface QuickModelContext {
  manager: Pick<RuntimeProviderManager, 'selection' | 'select' | 'snapshot' | 'selectModel'>
  checkSender(): void
  readSettings(): AiSettings
  saveSettings(value: AiSettings): void
}

/** The chat control gets only checked model IDs. A route change always
 * requires a specific user selection and is revalidated in the main process. */
export async function quickModel(
  { manager, checkSender, readSettings, saveSettings }: QuickModelContext,
  pick?: unknown,
) {
  const initial = manager.selection()
  const check = () => {
    checkSender()
    if (manager.selection() !== initial)
      throw new Error('task_workspace_changed')
  }
  check()
  const { provider, model } = (pick ?? {}) as Record<string, unknown>
  if (pick !== undefined) {
    if (!isRuntimeModelSelection(model) || !model) throw new Error('Invalid model selection.')
    if (provider !== 'codex') {
      const meta = AI_PROVIDERS.find((p) => p.id === provider)
      if (!meta) throw new Error('Model unavailable.')
      const id = meta.id
      const settings = readSettings()
      const config = settings.providers[id]
      const options = { models: meta.models, defaultBaseUrl: providerDefaultBaseUrl(id) }
      const enabledModels = enabledModelIds(config, chatModelOptions(config, options))
      if (!hasChatApiConnection(id, config) || !enabledModels.includes(model))
        throw new Error('Model unavailable.')
      const customModels = rememberManualModels(config, options, [config.model])
      saveSettings({
        ...settings,
        provider: id,
        providers: {
          ...settings.providers,
          [id]: { ...config, model, customModels, enabledModels },
        },
      })
      if (initial !== 'api') await manager.select('api')
      return null
    }
  }
  let status = (await manager.snapshot()).providers.find((p) => p.id === 'codex')
  if (status?.ready && !status.models?.length)
    status = (await manager.snapshot(true)).providers.find((p) => p.id === 'codex')
  check()
  const models = status?.authenticated && status.ready ? accountModelIds(status) : []
  if (pick === undefined) {
    const current = status?.selectedModel || status?.defaultModel
    return { models, ...(current && models.includes(current) ? { current } : {}) }
  }
  if (typeof model !== 'string' || !models.includes(model)) throw new Error('Model unavailable.')
  await manager.selectModel('codex', model)
  check()
  if (initial !== 'codex') await manager.select('codex')
  return null
}

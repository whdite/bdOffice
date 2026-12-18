import {
  AI_PROVIDERS,
  activeProvider,
  chatModelOptions,
  enabledModelIds,
  providerDefaultBaseUrl,
  hasChatApiConnection,
  rememberManualModels,
  type AiProviderMeta,
  type AiProviderId,
  type AiSettings,
} from '@genoffice/ai-provider/browser'
export interface AiModelPickerGroup {
  readonly id: AiProviderId
  readonly endpoint?: string | undefined
  readonly label: string
  readonly models: readonly string[]
}
export interface AiModelPickerSelection {
  readonly provider: AiProviderId
  readonly endpoint?: string | undefined
  readonly model: string
}
function pickerMeta(meta: AiProviderMeta) {
  return {
    models: meta.models,
    defaultBaseUrl: providerDefaultBaseUrl(meta.id),
  }
}
export function aiModelPickerGroups(
  settings: AiSettings,
  _loggedIn: boolean,
): AiModelPickerGroup[] {
  if (settings.accountProvider) return []
  return configuredApiModelGroups(settings).filter(
    (group) => !!settings.providers[group.id]?.model.trim(),
  )
}

/** Settings can edit personal defaults even when the active runtime is a subscription. */
export function configuredApiModelGroups(settings: AiSettings): AiModelPickerGroup[] {
  return AI_PROVIDERS.flatMap((meta) => {
    const config = settings.providers?.[meta.id]
    if (!config || !hasChatApiConnection(meta.id, config)) return []
    const models = enabledModelIds(config, chatModelOptions(config, pickerMeta(meta)))
    // Some older compatible endpoints used display names outside current discovery rules.
    if (config.model && !models.includes(config.model)) models.unshift(config.model)
    return [{ id: meta.id, label: meta.label, models }]
  })
}
export function aiModelPickerSelection(settings: AiSettings): AiModelPickerSelection {
  const provider = activeProvider(settings)
  return { provider, model: settings.providers?.[provider]?.model ?? '' }
}
export function withAiModelSelection(
  settings: AiSettings,
  pick: AiModelPickerSelection,
): AiSettings {
  const config = settings.providers[pick.provider]
  const meta = AI_PROVIDERS.find((p) => p.id === pick.provider)
  const remembered =
    meta && config.model !== pick.model
      ? rememberManualModels(config, pickerMeta(meta), [config.model])
      : config.customModels
  return {
    ...settings,
    provider: pick.provider,
    providers: {
      ...settings.providers,
      [pick.provider]: {
        ...config,
        model: pick.model,
        ...(config.enabledModels
          ? { enabledModels: [...new Set([...enabledModelIds(config), pick.model])] }
          : {}),
        ...(remembered?.length ? { customModels: remembered } : {}),
      },
    },
  }
}

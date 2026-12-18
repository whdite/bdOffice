import { useEffect, useRef, useState } from 'react'
import { ModelChecklist } from './settings/ModelChecklist'
import { Dropdown } from '@genoffice/ui'
import {
  MODEL_CATALOG_TTL_MS,
  chatModelOptions,
  enabledModelIds,
  isModelId,
  modelCatalogBaseUrl,
  rememberManualModels,
  usableModelCatalog,
} from '@genoffice/ai-provider/browser'
import type { AiModelListErrorCode, AiProviderConfig, AiProviderId } from '@genoffice/ai-provider'
import type { AiCatalogEntry } from '../../shared/home-api'
import { aiModelCopy } from './ai-model-copy'

export function ApiModelPicker({
  provider,
  config,
  meta,
  label,
  lang,
  settledRevision,
  onChange,
  capability = 'chat',
}: {
  provider: AiProviderId
  config: AiProviderConfig
  meta: Pick<AiCatalogEntry, 'models' | 'defaultBaseUrl'>
  capability?: 'chat' | 'image'
  label: string
  lang: string
  settledRevision: number
  onChange(patch: Partial<AiProviderConfig>, userEdit?: boolean): void
}) {
  const copy = aiModelCopy(lang)
  const [opened, setOpened] = useState(0)
  const auto = config.autoDiscoverModels !== false
  const [refresh, setRefresh] = useState(0)
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState<AiModelListErrorCode | null>(null)
  const latest = useRef({ config, onChange })
  const cancelCurrent = useRef<(() => void) | null>(null)
  const lastManual = useRef(0)
  const editedModel = useRef(false)
  const previousModel = useRef('')
  const apiKey = config.apiKey
  const baseUrl = config.baseUrl ?? ''
  const defaultBaseUrl = meta.defaultBaseUrl
  const image = capability === 'image'
  const prefix = image ? 'set-ai-image-' : 'set-ai-'
  useEffect(() => {
    latest.current = { config, onChange }
  }, [config, onChange])

  useEffect(() => {
    let current = true
    let requestId: string | undefined
    const cancel = () => {
      current = false
      if (requestId) void window.aiOffice.cancelAiModelList?.(requestId).catch(() => {})
    }
    cancelCurrent.current = () => {
      cancel()
      setLoading(false)
      setError('cancelled')
    }
    setLoading(false)
    setError(null)
    const manual = refresh !== lastManual.current
    const cache = usableModelCatalog(latest.current.config, defaultBaseUrl)
    const age = cache ? Date.now() - cache.fetchedAt : Infinity
    const ready =
      !!modelCatalogBaseUrl(baseUrl.trim() || defaultBaseUrl) &&
      (!!apiKey.trim() || provider === 'custom')
    if (
      !window.aiOffice.listAiModels ||
      !ready ||
      (!manual && !auto) ||
      (!manual && age >= 0 && age < MODEL_CATALOG_TTL_MS)
    ) {
      return cancel
    }
    const timer = setTimeout(
      () => {
        // Never send a saved key to a half-entered hostname while the field is still being edited.
        if (
          !manual &&
          [prefix + 'key', prefix + 'base-url'].includes(document.activeElement?.id ?? '')
        )
          return
        lastManual.current = refresh
        requestId = crypto.randomUUID()
        setLoading(true)
        void window.aiOffice
          .listAiModels({
            requestId,
            provider,
            ...(image ? { capability: 'image' } : {}),
            config: { apiKey, baseUrl },
          })
          .then((result) => {
            const activeConfig = latest.current.config
            if (
              !current ||
              activeConfig.apiKey !== apiKey ||
              (activeConfig.baseUrl ?? '') !== baseUrl
            )
              return
            if (result.ok) {
              if (manual) setOpened((v) => v + 1)
              const suggested =
                image && !activeConfig.model.trim() && !editedModel.current
                  ? result.suggestedModel
                  : undefined
              latest.current.onChange(
                { modelCatalog: result.catalog, ...(suggested ? { model: suggested } : {}) },
                manual ||
                  !!suggested ||
                  JSON.stringify(activeConfig.modelCatalog?.reasoningCatalog) !==
                    JSON.stringify(result.catalog.reasoningCatalog),
              )
            } else setError(result.errorCode)
          })
          .catch(() => {
            if (current) setError('network')
          })
          .finally(() => {
            if (current) setLoading(false)
          })
      },
      manual ? 0 : 900,
    )
    return () => {
      clearTimeout(timer)
      cancel()
      cancelCurrent.current = null
    }
  }, [provider, apiKey, baseUrl, defaultBaseUrl, refresh, settledRevision, image, prefix, auto])

  const cache = usableModelCatalog(config, defaultBaseUrl)
  const models = chatModelOptions(config, meta)
  const enabled = enabledModelIds(config, models)
  const zh = lang.startsWith('zh')
  const ready =
    !!modelCatalogBaseUrl(baseUrl.trim() || defaultBaseUrl) &&
    (!!apiKey.trim() || provider === 'custom')
  const needsResponses =
    modelCatalogBaseUrl(baseUrl.trim() || defaultBaseUrl) === 'https://api.openai.com/v1' &&
    /^gpt-6-astra(?:$|-)/iu.test(config.model)
  return (
    <div className="set-model-section">
      <div className="set-field">
        <div className="set-field-text set-field-stack">
          <label className="set-field-label" htmlFor={prefix + 'model'}>
            {label}
          </label>
          <div className="set-field-desc">{image ? copy.imageModelHint : copy.modelHint}</div>
        </div>
        <div className="set-model-input">
          <input
            id={prefix + 'model'}
            list={image ? 'set-ai-image-model-options' : undefined}
            className="set-input"
            type="text"
            value={config.model}
            placeholder="model-id"
            maxLength={256}
            spellCheck={false}
            autoComplete="off"
            onFocus={() => {
              previousModel.current = config.model
            }}
            onChange={(event) => {
              editedModel.current = true
              onChange({ model: event.target.value.trim() })
            }}
            onBlur={() => {
              if (editedModel.current && isModelId(config.model)) {
                onChange({
                  ...(config.enabledModels ? { enabledModels: enabled } : {}),
                  customModels: rememberManualModels(
                    config,
                    meta,
                    image ? [config.model] : [config.model, previousModel.current],
                  ),
                })
              }
              editedModel.current = false
            }}
          />
          {image ? (
            <datalist id="set-ai-image-model-options">
              {(config.enabledModels ? enabled : models).map((model) => (
                <option key={model} value={model} />
              ))}
            </datalist>
          ) : (
            <Dropdown
              className="set-dd set-model-dropdown"
              value={config.model}
              options={models.map((model) => ({ value: model, label: model }))}
              ariaLabel={copy.chooseModel}
              disabled={!models.length}
              onPick={(model) =>
                onChange({
                  model,
                  enabledModels: [...new Set([...enabled, model])],
                  customModels: rememberManualModels(config, meta, [config.model]),
                })
              }
            />
          )}
        </div>
      </div>
      <label className="model-discovery-mode">
        <input
          type="checkbox"
          checked={auto}
          onChange={(e) => onChange({ autoDiscoverModels: e.target.checked })}
        />
        {zh ? '自动获取上游模型列表' : 'Fetch upstream models automatically'}
      </label>
      <div className="set-model-discovery">
        <div className="set-field-desc" role="status" aria-live="polite">
          {loading ? (
            copy.fetchingModels
          ) : error ? (
            <span className="set-runtime-error">
              {image && error === 'empty_list' ? copy.noImageModels : copy.modelErrors[error]}
            </span>
          ) : cache ? (
            `${copy.upstreamModels} · ${cache.models.length}`
          ) : (
            copy.presetModels
          )}
        </div>
        <button
          type="button"
          className="set-btn"
          disabled={!loading && !ready}
          onClick={() => (loading ? cancelCurrent.current?.() : setRefresh((value) => value + 1))}
        >
          {loading ? copy.cancelModels : cache ? copy.refreshModels : copy.fetchModels}
        </button>
      </div>
      <ModelChecklist
        key={opened}
        initiallyOpen={opened > 0}
        lang={lang}
        current={config.model}
        models={models}
        selected={enabled}
        onChange={(enabledModels) => onChange({ enabledModels })}
      />
      <p className="set-field-desc set-model-hint">
        {!auto
          ? zh
            ? '已关闭自动获取，仍可手动刷新并选择模型。'
            : 'Automatic discovery is off. You can still refresh manually.'
          : cache
            ? image
              ? copy.imageModelsSaved
              : copy.modelsSaved
            : copy.autoModels}
      </p>
      {cache && config.model && !cache.models.includes(config.model) && (
        <p className="set-field-desc set-model-hint">{copy.modelNotListed}</p>
      )}
      {!image && needsResponses && (
        <p className="set-field-desc set-model-hint">{copy.responsesRequired}</p>
      )}
    </div>
  )
}

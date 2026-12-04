import { useMemo, useState } from 'react'
import { configuredApiModelGroups, type AiModelPickerSelection } from '@genoffice/ui'
import type { AiProviderId, AiSettings } from '@genoffice/ai-provider/browser'
import { ProviderLogo } from '../provider-logos'

export function ConfiguredModels({
  settings,
  editing,
  lang,
  onEdit,
  onDefault,
}: {
  settings: AiSettings
  editing: AiProviderId
  lang: string
  onEdit(provider: AiProviderId): void
  onDefault(selection: AiModelPickerSelection): void
}) {
  const zh = lang.startsWith('zh')
  const groups = useMemo(() => configuredApiModelGroups(settings), [settings])
  const [search, setSearch] = useState('')
  const searchable = groups.reduce((n, g) => n + g.models.length, 0) > 12
  const filter = searchable ? search.trim().toLowerCase() : ''
  const active = groups.find((g) => g.id === settings.provider)
  const current = settings.providers[settings.provider].model
  const matches = groups.map((g) => ({
    ...g,
    models: g.models.filter((m) => !filter || (g.label + ' ' + m).toLowerCase().includes(filter)),
  }))
  const hasMatches = matches.some((g) => g.models.length > 0)
  const currentValue = active?.models.includes(current) ? JSON.stringify([active.id, current]) : ''
  return (
    <section className="set-model-overview" aria-label={zh ? '已录入的 API' : 'Configured APIs'}>
      <label htmlFor="set-default-chat-model">{zh ? '默认对话模型' : 'Default chat model'}</label>
      {searchable && (
        <input
          className="set-input"
          type="search"
          aria-label={zh ? '筛选默认模型' : 'Filter available models'}
          placeholder={zh ? '按服务商或模型 ID 筛选' : 'Filter by provider or model ID'}
          value={search}
          onChange={(e) => setSearch(e.target.value)}
        />
      )}
      <select
        id="set-default-chat-model"
        className="set-input"
        value={currentValue}
        disabled={!hasMatches && !currentValue}
        onChange={(e) => {
          const [provider, model] = JSON.parse(e.target.value) as [AiProviderId, string]
          onDefault({ provider, model })
          setSearch('')
        }}
      >
        <option value="" disabled>
          {groups.length
            ? zh
              ? '选择默认模型'
              : 'Choose a default model'
            : zh
              ? '添加 API 后可选择'
              : 'Add an API to select a model'}
        </option>
        {currentValue &&
          !matches.some((g) => g.id === active?.id && g.models.includes(current)) && (
            <option value={currentValue}>
              {active?.label} · {current}
            </option>
          )}
        {matches
          .filter((g) => g.models.length)
          .map((g) => (
            <optgroup key={g.id} label={g.label}>
              {g.models.map((m) => (
                <option key={m} value={JSON.stringify([g.id, m])}>
                  {g.label} · {m}
                </option>
              ))}
            </optgroup>
          ))}
      </select>
      {filter && !hasMatches && (
        <p role="status">{zh ? '没有匹配的模型。' : 'No matching models.'}</p>
      )}
      <h4>{zh ? '已录入的 API' : 'Configured APIs'}</h4>
      {groups.length ? (
        <div className="set-model-connections">
          {groups.map((g) => (
            <button
              type="button"
              key={g.id}
              aria-pressed={editing === g.id}
              onClick={() => onEdit(g.id)}
            >
              <ProviderLogo id={g.id} />
              <span className="set-model-name">
                <strong>{g.label}</strong>
                <small>
                  <span>
                    {settings.providers[g.id].model || (zh ? '尚未选择模型' : 'Choose a model')}
                  </span>
                  {g.models.length > 1 && (
                    <span className="set-model-count">
                      {zh ? `${g.models.length} 个型号` : `${g.models.length} models`}
                    </span>
                  )}
                </small>
              </span>
              {active?.id === g.id && current && <em>{zh ? '默认' : 'Default'}</em>}
            </button>
          ))}
        </div>
      ) : (
        <p>
          {zh
            ? '在下方选择服务商并填写连接信息。'
            : 'Choose a provider below and enter its connection details.'}
        </p>
      )}
    </section>
  )
}

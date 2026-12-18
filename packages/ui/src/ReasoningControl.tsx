import { useEffect, useRef, useState } from 'react'
import {
  modelReasoning,
  effortFor,
  isReasoningLevel,
  setModelEffort,
  type AiSettings,
  type EffortPreference,
  type ReasoningLevel,
  type AccountEffortInfo,
} from '@genoffice/ai-provider/browser'

const labels: Record<EffortPreference, [string, string]> = {
  auto: ['默认', 'Default'],
  none: ['关闭', 'Off'],
  minimal: ['极低', 'Minimal'],
  low: ['低', 'Low'],
  medium: ['中', 'Medium'],
  high: ['高', 'High'],
  xhigh: ['很高', 'Extra high'],
  max: ['最大', 'Max'],
  ultra: ['超高', 'Ultra'],
  persistent: ['持续推理', 'Persistent'],
}

export interface ReasoningControlProps {
  lang: string
  value: EffortPreference
  levels: ReasoningLevel[]
  model: string
  source?: 'catalog' | 'fallback'
  defaultEffort?: ReasoningLevel | undefined
  disabled?: boolean
  compact?: boolean
  onChange: (value: EffortPreference) => void
}
export function ReasoningControl({
  lang,
  value,
  levels,
  model,
  defaultEffort,
  source,
  disabled,
  compact,
  onChange,
}: ReasoningControlProps) {
  const zh = lang.startsWith('zh'),
    title = zh ? '思考强度' : 'Reasoning effort'
  const label = (id: EffortPreference) => labels[id][zh ? 0 : 1]
  const supported = !!levels.length
  const current = isReasoningLevel(value) && levels.includes(value) ? value : 'auto'
  const help = supported
    ? zh
      ? '较高强度可能增加耗时和用量，下次请求生效。'
      : 'Higher effort may take longer and use more tokens. Applies on the next request.'
    : zh
      ? '当前模型未提供可调的思考强度。'
      : 'Reasoning effort is unavailable for this model.'
  if (!supported && compact) return null
  return (
    <label
      className={'office-effort ' + (compact ? 'office-effort-chip' : 'set-field')}
      title={[model, help].filter(Boolean).join(' · ')}
    >
      {compact ? (
        <span aria-hidden="true" className="office-effort-mark">
          {zh ? '思考' : 'Effort'}
        </span>
      ) : (
        <span className="set-field-text">
          <span className="set-field-label">{title}</span>
          <span className="set-field-desc">
            {supported && source === 'fallback'
              ? zh
                ? '上游未列出档位，采用兼容设置。'
                : 'Using compatible levels because the upstream list omitted them.'
              : help}
          </span>
        </span>
      )}
      <select
        aria-label={title}
        value={current}
        disabled={disabled || !supported}
        onChange={(e) => {
          const v = e.currentTarget.value
          if (v === 'auto' || (isReasoningLevel(v) && levels.includes(v))) onChange(v)
        }}
      >
        <option value="auto">
          {label('auto')}
          {defaultEffort ? ' · ' + label(defaultEffort) : ''}
        </option>
        {levels.map((level) => (
          <option value={level} key={level}>
            {label(level)}
            {!compact && zh ? ' · ' + level : ''}
          </option>
        ))}
      </select>
    </label>
  )
}

type EffortBridge = {
  accountEffort: (update?: {
    model: string
    effort: EffortPreference
  }) => Promise<AccountEffortInfo | null>
  getSettings: () => Promise<AiSettings>
  setSettings: (settings: AiSettings, original?: AiSettings) => Promise<void>
  onSettingsChanged?: ((refresh: () => void) => () => void) | undefined
}
/** Keeps API credentials on the existing settings route and sends only a
 * model ID and one enumerated value on the signed-in account route. */
export function ComposerEffort({
  bridge,
  settings,
  lang,
}: {
  bridge: EffortBridge
  settings: AiSettings
  lang: string
}) {
  const [account, setAccount] = useState<AccountEffortInfo | null>(null)
  const [busy, setBusy] = useState(false)
  const [failed, setFailed] = useState(false)
  const ref = useRef(bridge)
  ref.current = bridge
  const codex = settings.accountProvider === 'codex'
  const langZh = lang.startsWith('zh')
  useEffect(() => {
    let alive = true,
      seq = 0
    setAccount(null)
    setFailed(false)
    if (!codex) return
    const refresh = () => {
      const run = ++seq
      void ref.current
        .accountEffort()
        .then((value) => {
          if (alive && seq === run) setAccount(value)
        })
        .catch(() => {
          if (alive && seq === run) setAccount(null)
        })
    }
    refresh()
    const off = ref.current.onSettingsChanged?.(refresh)
    return () => {
      alive = false
      off?.()
    }
  }, [codex])
  const provider = settings.provider
  const config = settings.providers[provider]
  if ((settings.accountProvider && !codex) || (codex && !account) || (!codex && !config))
    return null
  const model = codex ? account!.model : config.model
  const info = codex ? account! : modelReasoning(provider, config)
  const levels = info.levels
  const choose = async (effort: EffortPreference) => {
    if (busy) return
    setBusy(true)
    setFailed(false)
    try {
      if (codex) {
        const updated = await ref.current.accountEffort({ model, effort })
        if (!updated || updated.model !== model) throw new Error('Model changed')
        setAccount(updated)
      } else {
        const current = await ref.current.getSettings()
        const active = current.providers[provider]
        if (
          current.accountProvider ||
          current.provider !== provider ||
          !active ||
          active.model !== model ||
          active.baseUrl !== config.baseUrl
        )
          throw new Error('Model changed')
        await ref.current.setSettings(
          {
            ...current,
            providers: {
              ...current.providers,
              [provider]: { ...active, reasoningEfforts: setModelEffort(active, effort) },
            },
          },
          current,
        )
      }
    } catch {
      setFailed(true)
    } finally {
      setBusy(false)
    }
  }
  return (
    <>
      <ReasoningControl
        compact
        lang={lang}
        model={model}
        value={codex ? account!.value : effortFor(config)}
        levels={levels}
        defaultEffort={info.defaultEffort}
        disabled={busy}
        onChange={(v) => void choose(v)}
      />
      {failed && (
        <span className="office-effort-error" role="alert">
          {langZh ? '强度未保存，请检查当前模型' : 'Effort not saved. Check the active model.'}
        </span>
      )}
    </>
  )
}

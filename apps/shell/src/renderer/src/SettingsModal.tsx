import { ModelChecklist } from './settings/ModelChecklist'
import {accountModelIds} from '../../shared/runtime-provider-api'
import type { OfficePerformanceMode } from '@genoffice/office-core'
import { ReasoningControl } from '@genoffice/ui'
import {
  accountEfforts,
  modelReasoning,
  effortFor,
  setModelEffort,
} from '@genoffice/ai-provider/browser'
import { LocalSearchOptions } from './LocalSearchOptions'
import { Save20Regular as SaveSettingsIcon } from '@fluentui/react-icons'
import {DesktopAppearance} from './DesktopAppearance'
import {WhatsNew} from './WhatsNew'
import {History20Regular as LogIcon, Key20Regular as ApiKeyIcon, Person20Regular as LogInIcon, Image20Regular as MediaIcon, Globe20Regular as SearchWebIcon, ArrowSync20Regular as ConnectIcon, CompassNorthwest20Regular as TourIcon} from '@fluentui/react-icons'
import { useEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import {
  AI_CUSTOM_FONT_MAX_PX,
  AI_CUSTOM_FONT_MIN_PX,
  DEFAULT_AI_PANEL_PREFS,
  Dropdown,
  withAiModelSelection,
  aiPanelFontPx,
  clampAiCustomFontSize,
} from '@genoffice/ui'
import type { AiFontSize, AiPanelPrefs, AiPanelSide } from '@genoffice/ui'
import {
  DEFAULT_MAX_OUTPUT_TOKENS,
  MIN_MAX_OUTPUT_TOKENS,
  clampMaxOutputTokens,
  AI_IMAGE_PROVIDERS,
  AI_SEARCH_PROVIDERS,
  resolveAiSearchSettings,
  imageConfigurationError,
  invalidApiKey,
  hasChatApiConnection,
  imageProviderMeta,
  resolveImageSettings,
} from '@genoffice/ai-provider/browser'
import type { AiImageProviderConfig, AiImageProviderId, AiSettings } from '@genoffice/ai-provider'
import { aiModelCopy } from './ai-model-copy'
import { settingsCopy } from './settings-copy'
import { ApiModelPicker } from './ApiModelPicker'
import { sessionBudget } from '@genoffice/agent-core'
import { runLimitsLabel } from './workspace-chat-strings'
import { ConfiguredModels } from './settings/ConfiguredModels'
import { AccountLimits, ModelUsagePanel } from './settings/ModelUsagePanel'
import { useI18n } from './locale'
import type { StringKey, TFunc } from './locale'
import type { AiCatalogEntry, UiTheme } from '../../shared/home-api'
import type { ProviderStatus, RuntimeProvidersSnapshot } from '../../shared/runtime-provider-api'
import { accountCopy, accountErrorText } from '../../shared/account-copy'
import { ProviderLogo } from './provider-logos'
import { bigDogCopy } from './bigdog-copy'
import { BigDogWebsiteLink } from './BigDogWebsiteLink'
import { onboardingCopy, openOnboarding } from './onboarding-copy'
import { telemetryCopy, TELEMETRY_PREFERENCE_CHANGED } from './telemetry-copy'
import type { TelemetryStatus } from '../../shared/telemetry-protocol'
import { EnvironmentPanel } from './settings/EnvironmentPanel'
import { RemotePanel } from './settings/RemotePanel'
import { environmentCopy } from '../../shared/environment-copy'
import type { BigDogReleaseStatus } from '../../shared/bigdog-release'
import type { UpdateChannel, UpdateUiState } from '../../shared/update-api'
import appIcon from './assets/app-icon.svg'
import { Beaker20Regular, Phone20Regular, Desktop20Regular, Apps20Regular, Options20Regular, Sparkle20Regular, Info20Regular, PlugConnected20Regular } from '@fluentui/react-icons'
import { IntegrationsPane, skillUpdateDue } from './IntegrationsPane'
import { ExplorerSettingsPanel } from './ExplorerSettings'
import { BotSettingsPane } from './BotHome'
import { FoundSkills } from './FoundSkills'
import { DefaultAppSetting } from './DefaultAppSetting'
import { AUTHOR_NAME_MAX, CSV_IMPORT_DEFAULT_LIMIT_MB, CSV_IMPORT_LIMIT_CHOICES_MB, type AuthorNameSetting, type PdfDefaultZoom } from '../../shared/home-api'
import {
  MEASUREMENT_UNITS,
  isMeasurementUnit,
  type MeasurementUnit,
  type MeasurementUnitState,
} from '@genoffice/ui/measurement'

const UNIT_LABEL_KEYS = {
  in: 'setUnitIn',
  cm: 'setUnitCm',
  mm: 'setUnitMm',
  pt: 'setUnitPt',
  pi: 'setUnitPi',
} as const satisfies Record<MeasurementUnit, string>
import './settings.css'

// ── Settings modal (opened from the account menu) ─────────
// Two-pane dialog: section nav on the left, fields on the right.
// All values go through the existing home IPC; nothing is stored locally.

// sorted by ISO 639 language code — native-script labels have no natural
// shared alphabet, so the code is the ordering key
const LANG_OPTIONS = [
  { value: 'ar', label: 'العربية' },
  { value: 'cs', label: 'Čeština' },
  { value: 'de', label: 'Deutsch' },
  { value: 'en', label: 'English' },
  { value: 'es', label: 'Español' },
  { value: 'fr', label: 'Français' },
  { value: 'he', label: 'עברית' },
  { value: 'hi', label: 'हिन्दी' },
  { value: 'id', label: 'Bahasa Indonesia' },
  { value: 'it', label: 'Italiano' },
  { value: 'ja', label: '日本語' },
  { value: 'ko', label: '한국어' },
  { value: 'ms', label: 'Bahasa Melayu' },
  { value: 'nl', label: 'Nederlands' },
  { value: 'pl', label: 'Polski' },
  { value: 'pt', label: 'Português' },
  { value: 'ru', label: 'Русский' },
  { value: 'th', label: 'ไทย' },
  { value: 'zh', label: '简体中文' },
  { value: 'zh-TW', label: '繁體中文' },
] as const



const AI_FONT_SIZE_OPTIONS = [
  { value: 'default', labelKey: 'aiFontSizeDefault' },
  { value: 'large', labelKey: 'aiFontSizeLarge' },
  { value: 'xlarge', labelKey: 'aiFontSizeXLarge' },
  { value: 'custom', labelKey: 'aiFontSizeCustom' },
] as const satisfies readonly { value: AiFontSize; labelKey: StringKey }[]

const CHANNEL_OPTIONS = [
  { value: 'stable', labelKey: 'channelStable' },
  { value: 'beta', labelKey: 'channelBeta' },
] as const satisfies readonly { value: 'stable' | 'beta'; labelKey: StringKey }[]

/** px stepper for the custom AI panel text size; in-range values apply live,
 * out-of-range or partial input is clamped on blur */
function CustomFontSizeInput({
  value,
  label,
  onCommit,
}: {
  value: number
  label: string
  onCommit: (px: number) => void
}) {
  const [draft, setDraft] = useState(String(value))
  const [editing, setEditing] = useState(false)
  const shown = editing ? draft : String(value)
  const commit = (raw: string) => {
    const px = clampAiCustomFontSize(raw)
    if (px !== null && px !== value) onCommit(px)
  }
  return (
    <label className="set-num">
      <input
        type="number"
        className="set-input set-num-input"
        aria-label={label}
        min={AI_CUSTOM_FONT_MIN_PX}
        max={AI_CUSTOM_FONT_MAX_PX}
        step={1}
        value={shown}
        onFocus={() => {
          setDraft(String(value))
          setEditing(true)
        }}
        onChange={(e) => {
          setDraft(e.target.value)
          const n = Number(e.target.value)
          if (Number.isInteger(n) && n >= AI_CUSTOM_FONT_MIN_PX && n <= AI_CUSTOM_FONT_MAX_PX) {
            onCommit(n)
          }
        }}
        onBlur={() => {
          commit(draft)
          setEditing(false)
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') e.currentTarget.blur()
        }}
      />
      <span className="set-num-unit">px</span>
    </label>
  )
}

type SectionId =
  'aiModel' | 'general' | 'environment' | 'remote' | 'integrations' | 'skills' | 'experiments' | 'about'
export interface SettingsTarget {
  section: string
  anchor?: string
  block?: string
}

const SECTIONS: readonly { id: SectionId; labelKey: StringKey | 'environment' | 'remote' | 'experiments' }[] = [
  { id: 'aiModel', labelKey: 'setSecAiModel' },
  { id: 'general', labelKey: 'setSecGeneral' },
  { id: 'environment', labelKey: 'environment' },
  { id: 'remote', labelKey: 'remote' },
  { id: 'integrations', labelKey: 'setSecIntegrations' },
  { id: 'skills', labelKey: 'setSecSkills' },
  { id: 'experiments', labelKey: 'experiments' },
  { id: 'about', labelKey: 'setSecAbout' },
]

const sectionIcons={aiModel:Sparkle20Regular,general:Options20Regular,environment:Desktop20Regular,
  remote:Phone20Regular,integrations:PlugConnected20Regular,skills:Apps20Regular,
  experiments:Beaker20Regular,about:Info20Regular} satisfies Record<SectionId,typeof Info20Regular>
function SectionIcon({id}:{id:SectionId}){
  const Icon=sectionIcons[id]
  return <Icon aria-hidden="true"/>
}

/** label-over-value field row with an optional right-aligned action */
function Field({
  label,
  value,
  valueTitle,
  action,
}: {
  label: string
  value: ReactNode
  valueTitle?: string
  action?: ReactNode
}) {
  return (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-label">{label}</div>
        <div className="set-field-value" data-tip={valueTitle}>
          {value}
        </div>
      </div>
      {action}
    </div>
  )
}

export function AccountConnections({ lang, page }: { lang: string; page: 'api' | 'accounts' }) {
  const copy = accountCopy(lang)
  const [snapshot, setSnapshot] = useState<RuntimeProvidersSnapshot | null>(null)
  const [busy, setBusy] = useState<string | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [refreshRevision, setRefreshRevision] = useState(0)
  const [readingLimits, setReadingLimits] = useState(false)

  useEffect(() => {
    let alive = true
    const getRuntimeProviders = window.aiOffice.getRuntimeProviders
    if (!getRuntimeProviders) {
      setSnapshot({ selection: 'api', providers: [] })
      return () => {
        alive = false
      }
    }
    setReadingLimits(page === 'accounts')
    void getRuntimeProviders(page === 'accounts')
      .then((value) => {
        if (alive) { setSnapshot(value); setError(null) }
      })
      .catch((reason) => {
        if (alive) setError(accountErrorText(reason, lang))
      })
      .finally(() => { if (alive) setReadingLimits(false) })
    return () => {
      alive = false
    }
  }, [lang, page, refreshRevision])

  const run = (key: string, action: () => Promise<RuntimeProvidersSnapshot>) => {
    setBusy(key)
    setError(null)
    void action()
      .then(value => {
        setSnapshot(value)
        if (page === 'accounts') setRefreshRevision(n => n + 1)
      })
      .catch((reason) => setError(accountErrorText(reason, lang)))
      .finally(() => setBusy(null))
  }

  const runtimeCard = (provider: ProviderStatus) => {
    const selected = snapshot?.selection === provider.id
    const detail = [copy.phase[provider.phase], provider.plan, provider.accountLabel]
      .filter(Boolean)
      .join(' · ')
    const working = busy?.endsWith(`:${provider.id}`) === true
    return (
      <div className={`set-runtime-card${selected ? ' selected' : ''}`} key={provider.id}>
        <div className={`set-runtime-mark ${provider.id}`} aria-hidden="true">
          <ProviderLogo id={provider.id === 'codex' ? 'openai' : 'anthropic'} />
        </div>
        <div className="set-runtime-copy">
          <div className="set-runtime-name">{provider.label}</div>
          <div className="set-runtime-meta">
            {provider.phase === 'blocked'
              ? copy.claudeUnavailable
              : provider.error
                ? accountErrorText(provider.error, lang)
                : detail}
          </div>
        </div>
        <div className="set-runtime-actions">
          {provider.installed && (
            <button
              className="set-runtime-link"
              disabled={busy !== null}
              onClick={() =>
                run(`update:${provider.id}`, () =>
                  window.aiOffice.installRuntimeProvider(provider.id),
                )
              }
            >
              {busy === `update:${provider.id}` ? copy.busy : copy.update}
            </button>
          )}
          <button
            className={selected ? 'set-btn' : 'set-btn primary'}
            disabled={busy !== null || (selected && provider.ready) || provider.phase === 'blocked'}
            onClick={() =>
              provider.ready
                ? run(`select:${provider.id}`, () =>
                    window.aiOffice.selectAgentRuntime(provider.id),
                  )
                : run(`connect:${provider.id}`, () =>
                    window.aiOffice.connectRuntimeProvider(provider.id),
                  )
            }
          >
            {working
              ? copy.busy
              : selected && provider.ready
                ? copy.selected
                : provider.phase === 'blocked'
                  ? copy.phase.blocked
                  : provider.ready
                    ? copy.use
                    : copy.connect}
          </button>
          {provider.authenticated && (
            <button
              className="set-runtime-link"
              disabled={busy !== null}
              onClick={() =>
                run(`logout:${provider.id}`, () =>
                  window.aiOffice.logoutRuntimeProvider(provider.id),
                )
              }
            >
              {copy.logout}
            </button>
          )}
        </div>
        {provider.id === 'codex' && provider.authenticated && provider.models?.length ? (
          <div className="set-account-model-budget">
            <label className="set-field">
              <span className="set-field-label">
                {lang.startsWith('zh') ? '对话模型' : 'Model'}
              </span>
              <select
                value={provider.selectedModel ?? ''}
                disabled={busy !== null}
                onChange={(event) => {
                  const model = event.currentTarget.value
                  run('model:codex', () => window.aiOffice.selectRuntimeModel('codex', model))
                }}
              >
                <option value="">
                  {lang.startsWith('zh') ? '默认' : 'Default'} · {provider.defaultModel}
                </option>
                {provider.models.map((model) => (
                  <option value={model} key={model}>
                    {model}
                  </option>
                ))}
              </select>
            </label>
            <ModelChecklist lang={lang} current={provider.selectedModel||provider.defaultModel||''}
              selected={accountModelIds(provider)} models={provider.models} disabled={busy!==null}
              onChange={models=>run('models:codex',()=>window.aiOffice.selectRuntimeModel('codex',provider.selectedModel??'',models))}/>
            <ReasoningControl
              lang={lang}
              model={provider.selectedModel || provider.defaultModel || ''}
              levels={accountEfforts(
                provider.selectedModel || provider.defaultModel || '',
                provider.reasoningCatalog,
              )}
              value={provider.selectedEffort ?? 'auto'}
              defaultEffort={
                provider.reasoningCatalog?.[provider.selectedModel || provider.defaultModel || '']
                  ?.defaultEffort
              }
              disabled={busy !== null}
              onChange={(value) =>
                run('effort:codex', () =>
                  window.aiOffice.selectRuntimeEffort(
                    'codex',
                    provider.selectedModel || provider.defaultModel || '',
                    value,
                  ),
                )
              }
            />
          </div>
        ) : null}
        {provider.authenticated && provider.limits && (
          <AccountLimits limits={provider.limits} lang={lang} />
        )}
      </div>
    )
  }

  return (
    <section className="set-runtime-section">
      {page === 'accounts' && (
        <div>
          <h4 id="set-runtime-heading" className="set-runtime-heading">
            {copy.title}
          </h4>
          <p className="set-runtime-description">{copy.description}</p>
        </div>
      )}
      {page === 'api' && (
        <div className={`set-runtime-card${snapshot?.selection === 'api' ? ' selected' : ''}`}>
          <div className="set-runtime-mark api" aria-hidden="true">
            API
          </div>
          <div className="set-runtime-copy">
            <div className="set-runtime-name">{copy.api}</div>
            <div className="set-runtime-meta">{copy.apiDetail}</div>
          </div>
          <button
            className={snapshot?.selection === 'api' ? 'set-btn' : 'set-btn primary'}
            disabled={!snapshot || snapshot.selection === 'api' || busy !== null}
            onClick={() => run('select:api', () => window.aiOffice.selectAgentRuntime('api'))}
          >
            {snapshot?.selection === 'api' ? copy.selected : copy.use}
          </button>
        </div>
      )}
      {page === 'accounts' && snapshot?.providers.map(runtimeCard)}
      {page === 'accounts' && snapshot?.providers.some(p => p.authenticated) && <button type="button" className="set-btn set-limit-refresh" aria-busy={readingLimits} disabled={busy !== null || readingLimits}
        onClick={() => setRefreshRevision(n => n + 1)}>{lang.startsWith('zh') ? '刷新订阅额度' : 'Refresh subscription limits'}</button>}
      {page === 'accounts' && <ModelUsagePanel source="account" lang={lang} />}
      {!snapshot && !error && <div className="set-runtime-loading">{copy.busy}</div>}
      {error && (
        <div className="set-runtime-error" role="status">
          {error}
        </div>
      )}
      {page === 'accounts' && <p className="set-runtime-boundary">{copy.boundary}</p>}
    </section>
  )
}

/** Chat API, official account login and image generation are independent pages. */
function AiModelPane({ t, lang,openFileSearch }: { t: TFunc; lang: string; openFileSearch?:boolean }) {
  const copy = aiModelCopy(lang)
  const [page, setPage] = useState<'api' | 'accounts' | 'images' | 'search'>(openFileSearch?'search':'api')
  const [catalog] = useState<AiCatalogEntry[]>(() => window.aiOffice.getAiProviders?.() ?? [])
  const [settings, setSettings] = useState<AiSettings | null>(null)
  const [editing, setEditing] = useState<AiSettings['provider']>()
  const editProvider = editing ?? settings?.provider
  const [dirty, setDirty] = useState(false)
  const [saved, setSaved] = useState(false)
  const [saving, setSaving] = useState(false)
  const [testing, setTesting] = useState(false)
  const [feedback, setFeedback] = useState<AiStatus | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)
  const [maxTokensDraft, setMaxTokensDraft] = useState<string | null>(null)
  const [modelDiscoveryRevision, setModelDiscoveryRevision] = useState(0)
  const revision = useRef(0)
  const feedbackRevision = useRef(0)
  const alive = useRef(true)
  const hasDraft = useRef(false)
  const original = useRef<AiSettings | undefined>(undefined)

  useEffect(() => {
    alive.current = true
    let current = true
    let reads = 0
    const reload = async () => {
      if (hasDraft.current) return
      const read = ++reads
      try {
        const s = await window.aiOffice.getAiSettings()
        if (current && read === reads && !hasDraft.current) {
          const loaded = { ...s, imageGeneration: resolveImageSettings(s.imageGeneration, s) }
          original.current = loaded
          setSettings(loaded)
          setLoadError(null)
        }
      } catch (error) {
        if (current && read === reads) setLoadError(error instanceof Error ? error.message : String(error))
      }
    }
    const off = window.aiOffice.onAiSettingsChanged?.(() => void reload())
    void reload()
    return () => {
      alive.current = false
      current = false
      off?.()
    }
  }, [])

  const touch = () => {
    hasDraft.current = true
    revision.current++
    feedbackRevision.current++
    setDirty(true)
    setSaved(false)
    setFeedback(null)
  }
  const updateConfig = (patch: Partial<AiSettings['providers']['openai']>, userEdit = true) => {
    if (
      !settings || !editProvider ||
      Object.entries(patch).every(
        ([key, value]) =>
          JSON.stringify(settings.providers[editProvider][key as keyof typeof patch]) ===
          JSON.stringify(value),
      )
    )
      return
    setSettings(previous => {
      if (!previous) return previous
      const original = previous.providers[editProvider]
      const changedEndpoint = (patch.apiKey !== undefined && patch.apiKey !== original.apiKey) ||
        (patch.baseUrl !== undefined && patch.baseUrl !== original.baseUrl)
      const updated = { ...original, ...patch, ...(changedEndpoint ? { modelCatalog: undefined, enabledModels:undefined, reasoningEfforts:undefined } : {}) }
      const firstConnection = userEdit && updated.model && hasChatApiConnection(editProvider, updated) &&
        !catalog.some(meta => previous.providers[meta.id].model && hasChatApiConnection(meta.id, previous.providers[meta.id]))
      return { ...previous, ...(firstConnection ? { provider: editProvider } : {}),
        providers: { ...previous.providers, [editProvider]: updated } }
    })
    if (userEdit) touch()
  }
  const updateImageConfig = (patch: Partial<AiImageProviderConfig>, userEdit = true) => {
    if (
      !settings?.imageGeneration ||
      Object.entries(patch).every(
        ([key, value]) =>
          settings.imageGeneration!.providers[settings.imageGeneration!.provider][
            key as keyof AiImageProviderConfig
          ] === value,
      )
    )
      return
    setSettings((previous) => {
      if (!previous) return previous
      const images = resolveImageSettings(previous.imageGeneration, previous)
      return {
        ...previous,
        imageGeneration: {
          ...images,
          providers: {
            ...images.providers,
            [images.provider]: {
              ...images.providers[images.provider],
              ...patch,
              ...((patch.apiKey !== undefined &&
                patch.apiKey !== images.providers[images.provider].apiKey) ||
              (patch.baseUrl !== undefined &&
                patch.baseUrl !== images.providers[images.provider].baseUrl)
                ? { modelCatalog: undefined, enabledModels:undefined }
                : {}),
            },
          },
        },
      }
    })
    if (userEdit) touch()
  }
  const commitMaxTokens = () => {
    if (maxTokensDraft === null || !settings) return
    setMaxTokensDraft(null)
    const next = clampMaxOutputTokens(Number(maxTokensDraft))
    if (next === (settings.maxOutputTokens ?? DEFAULT_MAX_OUTPUT_TOKENS)) return
    setSettings((previous) => (previous ? { ...previous, maxOutputTokens: next } : previous))
    touch()
  }
  const save = async () => {
    if (!settings || saving) return
    if (page === 'images' && settings.imageGeneration) {
      const images = settings.imageGeneration,
        current = images.providers[images.provider]
      if (invalidApiKey(current.apiKey)) {
        setFeedback({ kind: 'err', text: copy.modelErrors.invalid_key })
        document.getElementById('set-ai-image-key')?.focus()
        return
      }
    }
    const next =
      maxTokensDraft === null
        ? settings
        : {
            ...settings,
            maxOutputTokens: clampMaxOutputTokens(Number(maxTokensDraft)),
          }
    const version = revision.current
    setSaving(true)
    setFeedback(null)
    try {
      await window.aiOffice.setAiSettings(next, original.current)
      const committed = await window.aiOffice.getAiSettings()
      if (alive.current && revision.current === version) {
        original.current = committed
        hasDraft.current = false
        setSettings(committed)
        setMaxTokensDraft(null)
        setDirty(false)
        setSaved(true)
      }
    } catch (error) {
      if (alive.current && revision.current === version)
        setFeedback({ kind: 'err', text: error instanceof Error && error.message.includes('ai_connection_changed')
          ? (lang.startsWith('zh') ? '该连接刚在其他窗口更新，请重新打开设置核对后再保存。' : 'This connection changed in another window. Reopen Settings before saving.')
          : error instanceof Error ? error.message : copy.saveFailed })
    } finally {
      if (alive.current) setSaving(false)
    }
  }
  const test = async () => {
    if (!settings || testing) return
    const version = feedbackRevision.current
    setTesting(true)
    setFeedback(null)
    try {
      const result =
        page === 'search'
          ? await window.aiOffice.testAiSearchSettings({
              provider: search.provider,
              apiKey:
                search.provider === 'genspark' ? '' : search.providers[search.provider].apiKey,
            })
          : await window.aiOffice.testAiSettings({ ...settings, provider: editProvider ?? settings.provider })
      if (alive.current && feedbackRevision.current === version)
        setFeedback(
          result.ok
            ? { kind: 'ok', text: t('setAiTestOk') }
            : { kind: 'err', text: result.error || t('setAiTestFail') },
        )
    } catch (error) {
      if (alive.current && feedbackRevision.current === version)
        setFeedback({ kind: 'err', text: error instanceof Error ? error.message : String(error) })
    } finally {
      if (alive.current) setTesting(false)
    }
  }
  const meta = catalog.find((entry) => entry.id === editProvider)
  const config = settings && editProvider ? settings.providers[editProvider] : undefined
  const editConnection = (provider: AiSettings['provider']) => {
    setEditing(provider)
    setFeedback(null)
    feedbackRevision.current++
  }
  const images = settings?.imageGeneration
  const imageMeta = images && imageProviderMeta(images.provider)
  const imageConfig = images?.providers[images.provider]
  const pages = ['api', 'accounts', 'images', 'search'] as const
  const search = resolveAiSearchSettings(settings?.search)
  const switchPage = (next: typeof page) => {
    setPage(next)
    setFeedback(null)
    // Prevent late chat-test responses from appearing on a different page.
    feedbackRevision.current++
  }

  return (
    <>
      <h3 className="set-pane-title">{t('setSecAiModel')}</h3>
      <div className="set-ai-tabs" role="tablist" aria-label={copy.tabsLabel}>
        {pages.map((id, index) => (
          <button
            key={id}
            id={`set-ai-tab-${id}`}
            type="button"
            role="tab"
            aria-selected={page === id}
            aria-controls={`set-ai-panel-${id}`}
            tabIndex={page === id ? 0 : -1}
            onClick={() => switchPage(id)}
            onKeyDown={(event) => {
              const next =
                event.key === 'ArrowRight'
                  ? (index + 1) % pages.length
                  : event.key === 'ArrowLeft'
                    ? (index + pages.length - 1) % pages.length
                    : event.key === 'Home'
                      ? 0
                      : event.key === 'End'
                        ? pages.length - 1
                        : -1
              if (next < 0) return
              event.preventDefault()
              const nextPage = pages[next]!
              switchPage(nextPage)
              document.getElementById(`set-ai-tab-${nextPage}`)?.focus()
            }}
          >
            {id==='api'?<ApiKeyIcon aria-hidden="true"/>:id==='accounts'?<LogInIcon aria-hidden="true"/>:id==='images'?<MediaIcon aria-hidden="true"/>:<SearchWebIcon aria-hidden="true"/>}
            {copy.tabs[id]}
          </button>
        ))}
      </div>
      {dirty && (
        <p className="set-ai-draft" role="status">
          {copy.unsaved}
        </p>
      )}
      <div
        className="set-ai-page"
        role="tabpanel"
        id={`set-ai-panel-${page}`}
        aria-labelledby={`set-ai-tab-${page}`}
      >
        <div hidden={page === 'images' || page === 'search'}>
          <AccountConnections lang={lang} page={page === 'accounts' ? 'accounts' : 'api'} />
        </div>
        {page === 'search' && settings && (
          <>
            <LocalSearchOptions initiallyOpen={!!openFileSearch}/>
            <p className="set-field-desc set-ai-note">{copy.searchHint}</p>
            <div className="set-field">
              <label className="set-field-label" htmlFor="set-ai-search-provider">
                {copy.searchProvider}
              </label>
              <select
                id="set-ai-search-provider"
                className="set-input"
                value={search.provider}
                onChange={(event) => {
                  if (event.target.value === search.provider) return
                  setSettings({
                    ...settings,
                    search: { ...search, provider: event.target.value as typeof search.provider },
                  })
                  touch()
                }}
              >
                {AI_SEARCH_PROVIDERS.map((provider) => (
                  <option key={provider.id} value={provider.id}>
                    {provider.id === 'genspark' ? copy.searchDefault : provider.label}
                  </option>
                ))}
              </select>
            </div>
            {search.provider !== 'genspark' && (
              <>
                <p className="set-field-desc">
                  {search.provider === 'parallel' ? copy.parallelKeyHint : copy.searchKeyHint}
                </p>
                <div className="set-field">
                  <label className="set-field-label" htmlFor="set-ai-search-key">
                    API Key
                  </label>
                  <input
                    id="set-ai-search-key"
                    className="set-input"
                    type="password"
                    autoComplete="off"
                    value={search.providers[search.provider].apiKey}
                    onChange={(event) => {
                      setSettings({
                        ...settings,
                        search: {
                          ...search,
                          providers: {
                            ...search.providers,
                            [search.provider]: { apiKey: event.target.value.trim() },
                          },
                        },
                      })
                      touch()
                    }}
                  />
                </div>
              </>
            )}
          </>
        )}
        {page !== 'accounts' && loadError && (
          <p className="set-runtime-error" role="alert">
            {copy.loadFailed}: {loadError}
          </p>
        )}
        {page !== 'accounts' && !settings && !loadError && <p>{copy.loading}</p>}
        {page === 'api' && settings && config && editProvider && (
          <>
            <ConfiguredModels settings={settings} editing={editProvider} lang={lang} onEdit={editConnection}
              onDefault={pick => {
                setSettings(previous => previous ? withAiModelSelection(previous, pick) : previous)
                editConnection(pick.provider)
                touch()
              }} />
            <ModelUsagePanel source="api" lang={lang} />
            <div className="set-field">
              <div className="set-field-text">
                <label className="set-field-label">{t('setAiProvider')}</label>
              </div>
              <Dropdown
                className="set-dd"
                value={editProvider}
                ariaLabel={t('setAiProvider')}
                options={catalog.map((entry) => ({
                  value: entry.id,
                  label: entry.label,
                  render: (
                    <>
                      <ProviderLogo id={entry.id} />
                      {entry.label}
                    </>
                  ),
                }))}
                onPick={(value) => editConnection(value as AiSettings['provider'])}
              />
            </div>
            {meta && (
              <ApiModelPicker
                key={editProvider}
                provider={editProvider}
                config={config}
                meta={meta}
                label={t('setAiModelId')}
                lang={lang}
                settledRevision={modelDiscoveryRevision}
                onChange={updateConfig}
              />
            )}
            <ReasoningControl
              lang={lang}
              model={config.model}
              value={effortFor(config)}
              {...modelReasoning(editProvider,config)}
              disabled={testing || saving}
              onChange={(value) =>
                updateConfig({ reasoningEfforts: setModelEffort(config, value) })
              }
            />
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-ai-max-tokens">
                    {t('setAiMaxTokens')}
                  </label>
                  <div className="set-field-desc">{t('setAiMaxTokensDesc')}</div>
                </div>
              </div>
              <input
                id="set-ai-max-tokens"
                className="set-input"
                type="number"
                min={MIN_MAX_OUTPUT_TOKENS}
                step={1}
                placeholder={lang.startsWith('zh') ? '跟随模型' : 'Model default'}
                value={maxTokensDraft ?? (settings.maxOutputTokens ? String(settings.maxOutputTokens) : '')}
                onChange={(event) => {
                  setMaxTokensDraft(event.target.value)
                  touch()
                }}
                onBlur={commitMaxTokens}
              />
            </div>
            <div className="set-field">
              <div className="set-field-text"><span className="set-field-label">{lang.startsWith('zh') ? '默认任务预算' : 'Default task budget'}</span></div>
              <span className="set-field-value">{runLimitsLabel(sessionBudget(true),lang.startsWith('zh'))}</span>
            </div>
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-ai-key">
                    {t('setAiApiKey')}
                  </label>
                  <div className="set-field-desc">{t('setAiKeyHint')}</div>
                </div>
              </div>
              <input
                id="set-ai-key"
                className="set-input"
                type="password"
                value={config.apiKey}
                placeholder={meta?.keyPlaceholder ?? 'API Key'}
                spellCheck={false}
                autoComplete="off"
                onChange={(event) => updateConfig({ apiKey: event.target.value.trim() })}
                onBlur={() => setModelDiscoveryRevision((value) => value + 1)}
              />
            </div>
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-ai-base-url">
                    {t('setAiBaseUrl')}
                  </label>
                  {!meta?.needsBaseUrl && (
                    <div className="set-field-desc">{t('setAiBaseUrlHint')}</div>
                  )}
                </div>
              </div>
              <input
                id="set-ai-base-url"
                className="set-input"
                type="text"
                value={config.baseUrl ?? ''}
                placeholder={meta?.needsBaseUrl ? 'https://…/v1' : meta?.defaultBaseUrl}
                spellCheck={false}
                onChange={(event) => updateConfig({ baseUrl: event.target.value.trim() })}
                onBlur={() => setModelDiscoveryRevision((value) => value + 1)}
              />
            </div>
          </>
        )}
        {page === 'images' && images && imageMeta && imageConfig && (
          <>
            <p className="set-field-desc set-ai-note">{copy.imageHint}</p>
            <div className="set-field">
              <div className="set-field-text">
                <label className="set-field-label">{copy.imageProvider}</label>
              </div>
              <Dropdown
                className="set-dd"
                value={images.provider}
                ariaLabel={copy.imageProvider}
                options={AI_IMAGE_PROVIDERS.map((entry) => ({
                  value: entry.id,
                  label: entry.label,
                  render: (
                    <>
                      <ProviderLogo id={entry.id} />
                      {entry.label}
                    </>
                  ),
                }))}
                onPick={(value) => {
                  if (value === images.provider) return
                  setSettings((previous) =>
                    previous
                      ? {
                          ...previous,
                          imageGeneration: {
                            ...resolveImageSettings(previous.imageGeneration, previous),
                            provider: value as AiImageProviderId,
                          },
                        }
                      : previous,
                  )
                  touch()
                }}
              />
            </div>
            {(images.provider === 'custom' || images.provider === 'qwen') && (
              <div className="set-ai-protocol">
                <span>{copy.protocol}</span>
                <code>{imageMeta.protocol}</code>
                <p>
                  {images.provider === 'custom'
                    ? copy.customHint
                    : images.provider === 'qwen'
                      ? copy.qwenHint
                      : copy.imageBaseHint}
                </p>
              </div>
            )}
            <ApiModelPicker
              key={'image-' + images.provider}
              capability="image"
              provider={images.provider}
              config={imageConfig}
              meta={imageMeta}
              label={copy.imageModel}
              lang={lang}
              settledRevision={modelDiscoveryRevision}
              onChange={updateImageConfig}
            />
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-ai-image-key">
                    {copy.imageKey}
                  </label>
                  <div className="set-field-desc">{copy.imageKeyHint}</div>
                </div>
              </div>
              <input
                id="set-ai-image-key"
                className="set-input"
                type="password"
                value={imageConfig.apiKey}
                placeholder={imageMeta.keyPlaceholder}
                spellCheck={false}
                autoComplete="off"
                onChange={(event) => updateImageConfig({ apiKey: event.target.value.trim() })}
                onBlur={() => setModelDiscoveryRevision((value) => value + 1)}
              />
            </div>
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-ai-image-base-url">
                    {copy.imageBase}
                  </label>
                  <div className="set-field-desc">{copy.imageBaseHint}</div>
                </div>
              </div>
              <input
                id="set-ai-image-base-url"
                className="set-input"
                type="text"
                value={imageConfig.baseUrl ?? ''}
                placeholder={imageMeta.defaultBaseUrl || 'https://…/v1'}
                spellCheck={false}
                onChange={(event) => updateImageConfig({ baseUrl: event.target.value.trim() })}
                onBlur={() => setModelDiscoveryRevision((value) => value + 1)}
              />
            </div>
            <p className="set-field-desc set-ai-note">{copy.imageCheckHint}</p>
          </>
        )}
      </div>
      {page !== 'accounts' && settings && (
        <div className="set-pane-footer">
          <AiStatusPill
            status={
              feedback ??
              (saving
                ? { kind: 'testing', text: copy.saving }
                : testing && (page === 'api' || page === 'search')
                  ? { kind: 'testing', text: t('setAiTesting') }
                  : saved
                    ? { kind: 'ok', text: t('setAiSaved') }
                    : null)
            }
          />
          {page === 'api' || page === 'search' ? (
            <button
              className="set-btn"
              disabled={testing || saving}
              aria-busy={testing}
              onClick={() => void test()}
            >
              <ConnectIcon aria-hidden="true"/>{testing ? t('setAiTesting') : t('setAiTest')}
            </button>
          ) : (
            <button
              className="set-btn"
              onClick={() => {
                if (!images || !imageConfig) return
                const error = imageConfigurationError(images.provider, imageConfig, lang)
                setFeedback(
                  error ? { kind: 'err', text: error } : { kind: 'ok', text: copy.imageChecked },
                )
              }}
            >
              {copy.checkImage}
            </button>
          )}
          <button
            className="set-btn primary"
            disabled={!dirty || saving}
            aria-busy={saving}
            onClick={() => void save()}
          >
            {!saving&&<SaveSettingsIcon aria-hidden="true"/>}{saving ? copy.saving : t('setAiSave')}
          </button>
        </div>
      )}
    </>
  )
}

interface AiStatus {
  kind: 'testing' | 'ok' | 'err'
  text: string
}

/** colored feedback pill in the AI pane footer: spinner while testing, then success/error */
function AiStatusPill({ status }: { status: AiStatus | null }) {
  if (!status) return null
  return (
    <span
      className={`set-ai-status ${status.kind}`}
      role="status"
      // error text (HTTP body, network message) can be long — full text via native tooltip
      title={status.kind === 'err' ? status.text : undefined}
    >
      {status.kind === 'testing' ? (
        <span className="set-ai-spin" aria-hidden="true" />
      ) : status.kind === 'ok' ? (
        <svg
          className="set-ai-status-icon"
          width="14"
          height="14"
          viewBox="0 0 14 14"
          aria-hidden="true"
        >
          <circle cx="7" cy="7" r="6.3" fill="currentColor" opacity="0.16" />
          <path
            d="M4.2 7.3l1.9 1.9 3.7-4.3"
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinecap="round"
            strokeLinejoin="round"
            fill="none"
          />
        </svg>
      ) : (
        <svg
          className="set-ai-status-icon"
          width="14"
          height="14"
          viewBox="0 0 14 14"
          aria-hidden="true"
        >
          <circle cx="7" cy="7" r="6.3" fill="currentColor" opacity="0.16" />
          <path d="M7 3.8v3.9" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
          <circle cx="7" cy="10.1" r="1" fill="currentColor" />
        </svg>
      )}
      <span className="set-ai-status-text">{status.text}</span>
    </span>
  )
}

export interface SettingsModalProps {
  onClose: () => void
  initialSection?: string | undefined
  initialBlock?:string|undefined
  /** an installed skill is older than the bundled one: dot on the Integrations entry */
  skillUpdateDue?: boolean
  onSkillUpdateDue?: (due: boolean) => void
}

export function SettingsModal({
  onClose,
  initialSection,
  initialBlock,
  skillUpdateDue: updateDue = false,
  onSkillUpdateDue,
}: SettingsModalProps) {
  const { lang, setLang, t } = useI18n()
  const uiCopy = settingsCopy(lang)
  const [section, setSection] = useState<SectionId>(
    SECTIONS.some((entry) => entry.id === initialSection)
      ? (initialSection as SectionId)
      : 'aiModel',
  )
  useEffect(() => {
    if (SECTIONS.some((entry) => entry.id === initialSection))
      setSection(initialSection as SectionId)
  }, [initialSection])
  const sectionLabel = (item:typeof SECTIONS[number])=>item.labelKey==='experiments'?(lang.startsWith('zh')?'实验功能':'Experiments'):
    item.labelKey==='remote'?(lang.startsWith('zh')?'手机协作':'Phone collaboration'):
    item.labelKey==='environment'?environmentCopy(lang).section:t(item.labelKey)
  const [theme, setTheme] = useState<UiTheme>('system')
  const [unitState, setUnitState] = useState<MeasurementUnitState | null>(null)
  const [csvLimitMb, setCsvLimitMb] = useState(CSV_IMPORT_DEFAULT_LIMIT_MB)
  const [performanceMode, setPerformanceMode] = useState<OfficePerformanceMode>('auto')
  const [tabSleepOn, setTabSleepOn] = useState(true)
  const [stayOnHomeOn, setStayOnHomeOn] = useState(false)
  const [restoreSessionOn, setRestoreSessionOn] = useState(true)
  const [excludedFolders, setExcludedFoldersList] = useState<string[]>([])
  const [authorName, setAuthorName] = useState<AuthorNameSetting>({ value: '', fallback: '' })
  const [legacyImportPrompt, setLegacyImportPrompt] = useState(true)
  const [pdfDefaultZoom, setPdfDefaultZoom] = useState<PdfDefaultZoom>('width')
  const [saveDir, setSaveDir] = useState('')
  const [analyticsOn, setAnalyticsOn] = useState(false)
  const [telemetryStatus, setTelemetryStatus] = useState<TelemetryStatus | null>(null)
  const usageCopy = telemetryCopy(lang)
  const [analyticsSaving, setAnalyticsSaving] = useState(false)
  const [autoSaveOn, setAutoSaveOn] = useState(false)
  const [aiPrefs, setAiPrefs] = useState<AiPanelPrefs>(DEFAULT_AI_PANEL_PREFS)
  const [channel, setChannel] = useState<UpdateChannel>('stable')
  const [appVersion, setAppVersion] = useState('')
  const [showLog,setShowLog]=useState(false)
  const brand = bigDogCopy(lang)
  const [releaseStatus, setReleaseStatus] = useState<BigDogReleaseStatus | null>(null)
  const [updateState, setUpdateState] = useState<UpdateUiState | null>(null)
  const [releaseBusy, setReleaseBusy] = useState(false)
  const [releaseError, setReleaseError] = useState('')
  useEffect(() => {
    let alive = true
    let received = false
    const unsubscribe = window.aiOffice.onUpdateStateChanged?.((state) => {
      received = true
      if (alive) setUpdateState(state)
    })
    void window.aiOffice.getUpdateState?.().then((state) => {
      if (alive && !received) setUpdateState(state)
    }).catch(() => {})
    return () => { alive = false; unsubscribe?.() }
  }, [])

  const [generalFeedback, setGeneralFeedback] = useState<AiStatus | null>(null)
  const [generalBusy, setGeneralBusy] = useState(false)
  const generalRevision = useRef(0)
  const generalQueue = useRef(Promise.resolve())
  const mounted = useRef(true)

  useEffect(() => {
    let alive = true
    mounted.current = true
    void window.aiOffice.getTheme?.().then((th) => {
      if (alive) setTheme(th)
    })
    void window.aiOffice
      .getMeasurementUnit?.()
      .then((state) => {
        if (alive) setUnitState(state)
      })
      .catch(() => undefined)
    void window.aiOffice
      .getPerformanceMode?.()
      .then((mode) => {
        if (alive) setPerformanceMode(mode)
      })
      .catch(() => undefined)
    void window.aiOffice.getTabSleepEnabled?.().then((on) => {
      if (alive) setTabSleepOn(on)
    })
    void window.aiOffice.getStayOnHome?.().then((on) => {
      if (alive) setStayOnHomeOn(on)
    })
    void window.aiOffice.getCsvImportLimit?.().then((mb) => {
      if (alive && mb > 0) setCsvLimitMb(mb)
    })
    void window.aiOffice.getRestoreLastSession?.().then((on) => {
      if (alive) setRestoreSessionOn(on)
    })
    void window.aiOffice.getExcludedFolders?.().then((list) => {
      if (alive) setExcludedFoldersList(list ?? [])
    })
    void window.aiOffice.getLegacyImportPrompt?.().then((v) => {
      if (alive) setLegacyImportPrompt(v)
    })
    void window.aiOffice.getPdfDefaultZoom?.().then((v) => {
      if (alive) setPdfDefaultZoom(v)
    })
    void window.aiOffice.getAuthorName?.().then((v) => {
      if (alive) setAuthorName(v)
    })
    void window.aiOffice.getDefaultSaveDir?.().then((dir) => {
      if (alive && dir) setSaveDir(dir)
    })
    void window.aiOffice.getAnalyticsEnabled?.().then((on) => {
      if (alive) setAnalyticsOn(on === true)
    })
    void window.aiOffice
      .getTelemetryStatus?.()
      .then((status) => {
        if (alive) {
          setTelemetryStatus(status)
          setAnalyticsOn(status.experienceEnabled)
        }
      })
      .catch(() => {})
    void window.aiOffice.getAutoSaveDefault?.().then((v) => {
      if (alive) setAutoSaveOn(v.on)
    })
    void window.aiOffice.getAiPanelPrefs?.().then((prefs) => {
      if (alive) setAiPrefs(prefs)
    })
    void window.aiOffice.getUpdateChannel?.().then((ch) => {
      if (alive) setChannel(ch)
    })
    void window.aiOffice.getAppVersion?.().then((v) => {
      if (alive && v) setAppVersion(v)
    })
    return () => {
      alive = false
      mounted.current = false
    }
  }, [])

  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if(e.key !== 'Escape'||e.defaultPrevented)return
      // A native base-select picker consumes Escape after the DOM key event.
      if(typeof CSS!=='undefined'&&CSS.supports('selector(select:open)')&&document.querySelector('select:open'))return
      if(e.target instanceof HTMLOptionElement||document.querySelector('.gs-dd-pop'))return
      onClose()
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [onClose])

  const releaseRequest = useRef(false)
  const checkRelease = async (next?: UpdateChannel) => {
    if (releaseRequest.current) return
    releaseRequest.current = true
    setReleaseBusy(true)
    setReleaseError('')
    setReleaseStatus(null)
    try {
      if (next) {
        await window.aiOffice.setUpdateChannel(next)
        if (mounted.current) setChannel(next)
      }
      const status = await window.aiOffice.checkBigDogRelease()
      if (mounted.current) setReleaseStatus(status)
    } catch {
      if (mounted.current) setReleaseStatus({ phase: 'error' })
    } finally {
      releaseRequest.current = false
      if (mounted.current) setReleaseBusy(false)
    }
  }

  const generalAction = async (action: () => Promise<void | false>) => {
    const version = ++generalRevision.current
    setGeneralBusy(true)
    setGeneralFeedback({ kind: 'testing', text: uiCopy.saving })
    // Keep rapid custom-font edits in order; a late response cannot overwrite a newer patch.
    const operation = generalQueue.current.then(action)
    generalQueue.current = operation.then(
      () => {},
      () => {},
    )
    try {
      const result = await operation
      if (mounted.current && generalRevision.current === version)
        setGeneralFeedback(result === false ? null : { kind: 'ok', text: uiCopy.saved })
    } catch {
      if (mounted.current && generalRevision.current === version)
        setGeneralFeedback({ kind: 'err', text: uiCopy.saveFailed })
    } finally {
      if (mounted.current && generalRevision.current === version) setGeneralBusy(false)
    }
  }
  const applyTheme = (next: UiTheme) =>
    void generalAction(async () => {
      await window.aiOffice.setTheme(next)
      if (!mounted.current) return
      setTheme(next)
      if (next === 'system') document.documentElement.removeAttribute('data-theme')
      else document.documentElement.setAttribute('data-theme', next)
    })
  const updateAiPrefs = (patch: Partial<AiPanelPrefs>) => {
    void generalAction(async () => {
      const next = await window.aiOffice.setAiPanelPrefs(patch)
      if (mounted.current) setAiPrefs(next)
    })
  }

  const applyMeasurementUnit = (next: MeasurementUnit | null) => {
    void window.aiOffice
      .setMeasurementUnit?.(next)
      .then(setUnitState)
      .catch(() => undefined)
  }

  const addExcludedFolder = async (): Promise<void> => {
    const picked = await window.aiOffice.pickExcludedFolder?.()
    if (!picked) return
    const next = await window.aiOffice.setExcludedFolders?.([...excludedFolders, picked])
    setExcludedFoldersList(next ?? [])
  }
  const removeExcludedFolder = async (folder: string): Promise<void> => {
    const next = await window.aiOffice.setExcludedFolders?.(
      excludedFolders.filter((p) => p !== folder),
    )
    setExcludedFoldersList(next ?? [])
  }
  const commitAuthorName = () => {
    void window.aiOffice.setAuthorName?.(authorName.value).then(setAuthorName)
  }

  const changeSaveDir = () => {
    void generalAction(async () => {
      const dir = await window.aiOffice.pickDefaultSaveDir()
      if (!dir) return false
      if (mounted.current) setSaveDir(dir)
    })
  }

  return (
    <div
      className="set-overlay"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose()
      }}
    >
      <div className="set-dialog" inert={showLog} role="dialog" aria-modal="true" aria-label={t('settings')}>
        <div className="set-header">
          <h2 className="set-title"><img src={appIcon} alt=""/>{t('settings')}</h2>
          <h3 className="set-current-title" id="settings-section-heading">{sectionLabel(SECTIONS.find(s=>s.id===section)??SECTIONS[0]!)}</h3>
          <button className="set-close" onClick={onClose} aria-label={t('cancel')}>
            <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
              <path
                d="M2 2l10 10M12 2L2 12"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
              />
            </svg>
          </button>
        </div>
        <div className="set-body">
          <nav className="set-nav" aria-label={t('settings')}>
            {SECTIONS.map((s) => (
              <button
                key={s.id}
                data-section={s.id}
                className={`set-nav-item${section === s.id ? ' active' : ''}`}
                aria-current={section === s.id}
                onClick={() => setSection(s.id)}
              >
                <SectionIcon id={s.id} />
                <span>{sectionLabel(s)}</span>
                {s.id === 'integrations' && updateDue && (
                  <span className="set-nav-dot" role="img" aria-label={t('intgUpdateDue')} />
                )}
              </button>
            ))}
          </nav>
          <div key={section} className={`set-pane set-pane-${section}`} role="region" aria-labelledby="settings-section-heading">
            {section === 'experiments' && <BotSettingsPane onOpen={() => {
              onClose()
              window.dispatchEvent(new Event('bigdog-bot-open'))
            }} />}
            {section === 'aiModel' && <AiModelPane t={t} lang={lang} openFileSearch={initialBlock==='rerank'} />}
            {section === 'skills' && <FoundSkills t={t} />}
            {section === 'remote' && <RemotePanel />}
            {section === 'environment' && (
              <EnvironmentPanel
                onModels={() => setSection('aiModel')}
                onIntegrations={() => setSection('integrations')}
                onUpdates={() => setSection('about')}
                onClose={onClose}
              />
            )}
            {section === 'general' && (
              <>
                <DesktopAppearance theme={theme} onTheme={applyTheme} busy={generalBusy}/>
                <h3 className="set-pane-title">{t('setSecGeneral')}</h3>
                <Field
                  label={onboardingCopy(lang).reopen}
                  value={onboardingCopy(lang).reopenHint}
                  action={
                    <button
                      className="set-btn"
                      onClick={() => {
                        onClose()
                        openOnboarding()
                      }}
                    >
                      <TourIcon aria-hidden="true"/>{uiCopy.reopen}
                    </button>
                  }
                />
                <DefaultAppSetting t={t} />
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('language')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={lang}
                    ariaLabel={t('language')}
                    options={LANG_OPTIONS.map((opt) => ({ value: opt.value, label: opt.label }))}
                    onPick={(v) => setLang(v as typeof lang)}
                  />
                </div>

                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setAiPanelSide')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={aiPrefs.side}
                    disabled={generalBusy}
                    ariaLabel={t('setAiPanelSide')}
                    options={[
                      { value: 'left', label: t('aiPanelSideLeft') },
                      { value: 'right', label: t('aiPanelSideRight') },
                    ]}
                    onPick={(side) => updateAiPrefs({ side: side as AiPanelSide })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setAiFontSize')}</label>
                  </div>
                  {aiPrefs.fontSize === 'custom' && (
                    <CustomFontSizeInput
                      value={aiPrefs.customFontSize}
                      label={t('aiFontSizeCustom')}
                      onCommit={(px) => updateAiPrefs({ customFontSize: px })}
                    />
                  )}
                  <Dropdown
                    className="set-dd"
                    value={aiPrefs.fontSize}
                    disabled={generalBusy}
                    ariaLabel={t('setAiFontSize')}
                    options={AI_FONT_SIZE_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => {
                      const fontSize = v as AiFontSize
                      // start the custom size from the preset being left so nothing jumps
                      updateAiPrefs(
                        fontSize === 'custom' && aiPrefs.fontSize !== 'custom'
                          ? { fontSize, customFontSize: aiPanelFontPx(aiPrefs) }
                          : { fontSize },
                      )
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAiShowAskTrigger')}</div>
                      <div className="set-field-desc">{t('setAiShowAskTriggerDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    disabled={generalBusy}
                    aria-checked={aiPrefs.showAiAskTrigger}
                    aria-label={t('setAiShowAskTrigger')}
                    onClick={() => updateAiPrefs({ showAiAskTrigger: !aiPrefs.showAiAskTrigger })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAiSpellcheck')}</div>
                      <div className="set-field-desc">{t('setAiSpellcheckDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={aiPrefs.spellcheck}
                    disabled={generalBusy}
                    aria-label={t('setAiSpellcheck')}
                    onClick={() => updateAiPrefs({ spellcheck: !aiPrefs.spellcheck })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setMeasureUnits')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={unitState?.explicit ? unitState.unit : 'auto'}
                    ariaLabel={t('setMeasureUnits')}
                    options={[
                      { value: 'auto', label: t('setUnitAuto') },
                      ...MEASUREMENT_UNITS.map((unit) => ({
                        value: unit,
                        label: t(UNIT_LABEL_KEYS[unit]),
                      })),
                    ]}
                    onPick={(v) => applyMeasurementUnit(isMeasurementUnit(v) ? v : null)}
                  />
                </div>
                <h4 className="set-pane-subtitle">{t('setGrpAi')}</h4>
                <h4 className="set-pane-subtitle">{t('setGrpFiles')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label" htmlFor="set-author-name">
                        {t('setAuthorName')}
                      </label>
                      <div className="set-field-desc">{t('setAuthorNameDesc')}</div>
                    </div>
                  </div>
                  <input
                    id="set-author-name"
                    className="set-input"
                    type="text"
                    value={authorName.value}
                    placeholder={authorName.fallback}
                    maxLength={AUTHOR_NAME_MAX}
                    spellCheck={false}
                    autoComplete="off"
                    onChange={(e) => setAuthorName((prev) => ({ ...prev, value: e.target.value }))}
                    onBlur={commitAuthorName}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') e.currentTarget.blur()
                    }}
                  />
                </div>
                <Field
                  label={t('saveLocation')}
                  value={saveDir || '—'}
                  valueTitle={saveDir}
                  action={
                    <button className="set-btn" disabled={generalBusy} onClick={changeSaveDir}>
                      {t('setChange')}
                    </button>
                  }
                />
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setExcludedFolders')}</div>
                      <div className="set-field-desc">{t('setExcludedFoldersDesc')}</div>
                    </div>
                  </div>
                  <button className="set-btn" onClick={() => void addExcludedFolder()}>
                    {t('setExcludedFoldersAdd')}
                  </button>
                </div>
                {excludedFolders.length === 0 ? (
                  <div className="set-field-desc">{t('setExcludedFoldersEmpty')}</div>
                ) : (
                  excludedFolders.map((folder) => (
                    <div key={folder} className="set-field">
                      <div className="set-field-text">
                        <div className="set-field-stack">
                          <div className="set-field-label" title={folder}>
                            {folder}
                          </div>
                        </div>
                      </div>
                      <button
                        className="set-btn"
                        aria-label={t('setAiEndpointRemove')}
                        onClick={() => void removeExcludedFolder(folder)}
                      >
                        ✕
                      </button>
                    </div>
                  ))
                )}
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label" htmlFor="set-pdf-default-zoom">
                        {t('setPdfDefaultZoom')}
                      </label>
                      <div className="set-field-desc">{t('setPdfDefaultZoomDesc')}</div>
                    </div>
                  </div>
                  <select
                    id="set-pdf-default-zoom"
                    className="set-input"
                    value={pdfDefaultZoom}
                    onChange={(e) => {
                      const next = e.target.value as PdfDefaultZoom
                      setPdfDefaultZoom(next)
                      void window.aiOffice.setPdfDefaultZoom?.(next).then(setPdfDefaultZoom)
                    }}
                  >
                    <option value="width">{t('setPdfDefaultZoomWidth')}</option>
                    <option value="page">{t('setPdfDefaultZoomPage')}</option>
                    <option value="last">{t('setPdfDefaultZoomLast')}</option>
                  </select>
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setLegacyImportPrompt')}</div>
                      <div className="set-field-desc">{t('setLegacyImportPromptDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={legacyImportPrompt}
                    aria-label={t('setLegacyImportPrompt')}
                    onClick={() => {
                      const next = !legacyImportPrompt
                      setLegacyImportPrompt(next)
                      void window.aiOffice.setLegacyImportPrompt?.(next).then(setLegacyImportPrompt)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('csvImportLimit')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={String(csvLimitMb)}
                    ariaLabel={t('csvImportLimit')}
                    options={CSV_IMPORT_LIMIT_CHOICES_MB.map((mb) => ({
                      value: String(mb),
                      label: `${mb} MB`,
                    }))}
                    onPick={(v) => {
                      const mb = Number(v)
                      if (!Number.isInteger(mb)) return
                      setCsvLimitMb(mb)
                      void window.aiOffice.setCsvImportLimit?.(mb)
                    }}
                  />
                </div>
                <h4 className="set-pane-subtitle">{t('setGrpStartup')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setRestoreSession')}</div>
                      <div className="set-field-desc">{t('setRestoreSessionDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={restoreSessionOn}
                    aria-label={t('setRestoreSession')}
                    onClick={() => {
                      const next = !restoreSessionOn
                      setRestoreSessionOn(next)
                      void window.aiOffice.setRestoreLastSession?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setPerformanceMode')}</div>
                      <div className="set-field-desc">{t('setPerformanceDesc')}</div>
                    </div>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={performanceMode}
                    ariaLabel={t('setPerformanceMode')}
                    options={[
                      { value: 'auto', label: t('setPerformanceAuto') },
                      { value: 'economy', label: t('setPerformanceSaver') },
                      { value: 'responsive', label: t('setPerformanceFast') },
                    ]}
                    onPick={(value) => {
                      if (value !== 'auto' && value !== 'economy' && value !== 'responsive')
                        return
                      void window.aiOffice
                        .setPerformanceMode?.(value)
                        .then(() => {
                          setPerformanceMode(value)
                          window.dispatchEvent(new Event('bdo-performance-changed'))
                        })
                        .catch(() => undefined)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setTabSleep')}</div>
                      <div className="set-field-desc">{t('setTabSleepDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={tabSleepOn}
                    aria-label={t('setTabSleep')}
                    onClick={() => {
                      const next = !tabSleepOn
                      setTabSleepOn(next)
                      void window.aiOffice.setTabSleepEnabled?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAutoSave')}</div>
                      <div className="set-field-desc">{t('setAutoSaveDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={autoSaveOn}
                    disabled={generalBusy}
                    aria-label={t('setAutoSave')}
                    onClick={() => {
                      const next = !autoSaveOn
                      void generalAction(async () => {
                        await window.aiOffice.setAutoSaveDefault(next)
                        if (mounted.current) setAutoSaveOn(next)
                      })
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{usageCopy.basic}</div>
                      <div className="set-field-desc">{usageCopy.basicDesc}</div>
                      <div className="set-field-desc">{usageCopy.privacy}</div>
                      {telemetryStatus?.reportingBuild === false && (
                        <div className="set-field-desc">{usageCopy.dev}</div>
                      )}
                    </div>
                  </div>
                  <span className="set-field-desc">{usageCopy.once}</span>
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setStayOnHome')}</div>
                      <div className="set-field-desc">{t('setStayOnHomeDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={stayOnHomeOn}
                    aria-label={t('setStayOnHome')}
                    onClick={() => {
                      const next = !stayOnHomeOn
                      setStayOnHomeOn(next)
                      void window.aiOffice.setStayOnHome?.(next).catch(() => {})
                    }}
                  />
                </div>
                  <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{usageCopy.plan}</div>
                      <div className="set-field-desc">{usageCopy.planDesc}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={analyticsOn}
                    aria-label={usageCopy.plan}
                    disabled={analyticsSaving}
                    onClick={() => {
                      const next = !analyticsOn
                      setAnalyticsSaving(true)
                      const save =
                        telemetryStatus &&
                        !telemetryStatus.noticeAccepted &&
                        window.aiOffice.acceptTelemetryNotice
                          ? window.aiOffice.acceptTelemetryNotice(next)
                          : window.aiOffice.setAnalyticsEnabled(next)
                      void save
                        .then((persisted) => {
                          if (persisted) {
                            setAnalyticsOn(next)
                            void window.aiOffice
                              .getTelemetryStatus?.()
                              .then(setTelemetryStatus)
                              .catch(() => {})
                            window.dispatchEvent(new Event(TELEMETRY_PREFERENCE_CHANGED))
                          }
                        })
                        .catch(() => setGeneralFeedback({ kind: 'err', text: uiCopy.saveFailed }))
                        .finally(() => setAnalyticsSaving(false))
                    }}
                  />
                </div>
                <AiStatusPill status={generalFeedback} />
              </>
            )}
            {section === 'integrations' && (
              <>
                <ExplorerSettingsPanel zh={lang.startsWith('zh')} />
                <IntegrationsPane t={t} onStatus={(st) => onSkillUpdateDue?.(skillUpdateDue(st))} />
              </>
            )}
            {section === 'about' && (
              <>
                <h3 className="set-pane-title">{t('setSecAbout')}</h3>
                <div className="set-about-brand">
                  <img src={appIcon} alt="" />
                  <div>
                    <strong>{brand.product}</strong>
                  </div>
                </div>
                <Field label={t('versionLabel')} value={appVersion || '—'} action={
                  <button type="button" className="set-btn desk-release-link" onClick={()=>setShowLog(true)}>
                    <LogIcon aria-hidden="true"/>{lang.startsWith('zh')?'更新日志':"What’s new"}
                  </button>
                } />
                {showLog&&<WhatsNew version={appVersion} onClose={()=>setShowLog(false)}/>}
                <Field
                  label={brand.website}
                  value={<BigDogWebsiteLink className="set-about-website" showAddress />}
                />
                <p className="set-about-copy">{brand.productDescription}</p>
                <p className="set-field-desc">{brand.licenses}</p>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('updateChannel')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={channel}
                    ariaLabel={t('updateChannel')}
                    options={CHANNEL_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    disabled={releaseBusy}
                    onPick={(v) => void checkRelease(v === 'beta' ? 'beta' : 'stable')}
                  />
                </div>
                <div className="set-about-releases">
                  <strong>{brand.releases}</strong>
                  <p>{brand.releaseDescription}</p>
                  <div className="set-about-actions">
                    <button
                      className="set-btn"
                      disabled={releaseBusy}
                      aria-busy={releaseBusy}
                      onClick={() => void checkRelease()}
                    >
                      {releaseBusy ? brand.checking : brand.checkUpdates}
                    </button>
                    {updateState && (
                      <button className="set-btn"
                        onClick={() => {
                          setReleaseError('')
                          void window.aiOffice.openUpdateDialog().catch(() => setReleaseError(brand.checkFailed))
                        }}>
                        {updateState.phase === 'downloaded' ? brand.restartInstall : brand.updateInApp}
                      </button>
                    )}
                    <button
                      className="set-btn"
                      onClick={() => {
                        setReleaseError('')
                        void window.aiOffice
                          .openBigDogReleases(
                            releaseStatus?.phase === 'available'
                              ? releaseStatus.version
                              : undefined,
                          )
                          .catch(() => setReleaseError(brand.checkFailed))
                      }}
                    >
                      {brand.openReleases}
                    </button>
                    <button
                      className="set-btn"
                      onClick={() => {
                        setReleaseError('')
                        void window.aiOffice
                          .openGitHubRepo()
                          .catch(() => setReleaseError(brand.checkFailed))
                      }}
                    >
                      {brand.repository}
                    </button>
                  </div>
                  <p role={releaseError || releaseStatus?.phase === 'error' ? 'alert' : 'status'}>
                    {releaseError ||
                      (updateState && updateState.phase === 'downloading'
                        ? updateState.strings.downloading + ' ' + Math.round(updateState.percent) + '%'
                        : updateState?.detail ||
                      (releaseStatus?.phase === 'available'
                        ? brand.available(releaseStatus.version)
                        : releaseStatus?.phase === 'current'
                          ? brand.upToDate
                          : releaseStatus?.phase === 'error'
                            ? brand.checkFailed
                            : ''))}
                  </p>
                </div>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  )
}

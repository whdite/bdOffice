import { ComposerEffort } from './ReasoningControl'
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { Lang } from '@genoffice/i18n'
import type { AiSettings } from '@genoffice/ai-provider/browser'
import {
  aiModelPickerGroups,
  configuredApiModelGroups,
  aiModelPickerSelection,
  withAiModelSelection,
  type AiModelPickerSelection,
} from './ai-model-picker-options'
import { ProviderLogo } from './provider-logos'
import { useDismissablePopover } from './popover-dismiss'
import { AI_MODEL_PICKER_STRINGS } from './strings-ai-model-picker'

declare global {
  interface Window {
    officeModelRoutes?: {
      list(): Promise<{ models: string[]; current?: string }>
      select(provider: string, model: string): Promise<void>
    }
  }
}

/** Each app's preload exposes these under its own namespace; the panel adapts them. */
export interface AiModelPickerBridge {
  readonly getSettings: () => Promise<AiSettings>
  readonly setSettings: (settings: AiSettings, original?: AiSettings) => Promise<void>
  readonly accountEffort?: import('@genoffice/ai-provider/browser').AccountEffortBridge['accountEffort']
  /** fires after any renderer (this one, another tab, the shell settings page) saved ai-settings.json */
  readonly onSettingsChanged?: ((handler: () => void) => () => void) | undefined
  readonly gskLoggedIn?: (() => Promise<boolean>) | undefined
  /** shell: switch to Home and open Settings › AI Model */
  readonly openModelSettings?: (() => Promise<void> | void) | undefined
}

/**
 * Composer footer chip showing the active provider + model; the popover lists
 * every usable provider's models for a one-click switch (saved globally, the
 * same ai-settings.json the settings page edits) and ends with a row that
 * opens that page for keys and new vendors.
 */
export function AiModelPicker({
  bridge,
  lang,
}: {
  readonly bridge: AiModelPickerBridge
  readonly lang: Lang
}): React.JSX.Element | null {
  const strings = AI_MODEL_PICKER_STRINGS[lang] ?? AI_MODEL_PICKER_STRINGS.en
  const [settings, setSettings] = useState<AiSettings | null>(null)
  const [loggedIn, setLoggedIn] = useState(false)
  const [open, setOpen] = useState(false)
  const [account, setAccount] = useState<{ models: string[]; current?: string }>()
  const [choosing, setChoosing] = useState(false)
  const [pickError, setPickError] = useState(false)
  const [query, setQuery] = useState('')
  const revision = useRef(0)
  const zh = lang.startsWith('zh')
  const routes = typeof window === 'undefined' ? undefined : window.officeModelRoutes
  const [popStyle, setPopStyle] = useState<React.CSSProperties>({})
  const chipRef = useRef<HTMLButtonElement | null>(null)
  const popRef = useRef<HTMLDivElement | null>(null)

  // tests render panels without a preload bridge: a throwing getter must not take the panel down
  const refresh = useCallback(() => {
    const seq = ++revision.current
    Promise.resolve()
      .then(() => bridge.getSettings())
      .then(
        (value) => {
          if (seq === revision.current) setSettings(value)
        },
        () => {},
      )
    Promise.resolve()
      .then(() => bridge.gskLoggedIn?.() ?? false)
      .then(setLoggedIn, () => {})
  }, [bridge])

  useEffect(() => {
    refresh()
    window.addEventListener('focus', refresh)
    let off: (() => void) | undefined
    try {
      off = bridge.onSettingsChanged?.(refresh)
    } catch {
      off = undefined
    }
    return () => {
      window.removeEventListener('focus', refresh)
      off?.()
    }
  }, [bridge, refresh])

  const close = useCallback(() => setOpen(false), [])
  useDismissablePopover(open, close, {
    inside: () => [chipRef.current, popRef.current],
  })

  useEffect(() => {
    let alive = true
    if (!open || !routes) return
    void routes.list().then(
      (value) => {
        if (alive) setAccount(value)
      },
      () => {
        if (alive) setAccount(undefined)
      },
    )
    return () => {
      alive = false
    }
  }, [open, settings, routes])
  const groups = useMemo(() => {
    if (!settings) return []
    const available =
      settings.accountProvider && routes
        ? configuredApiModelGroups(settings).filter((g) => settings.providers[g.id].model)
        : aiModelPickerGroups(settings, loggedIn)
    if (routes && account?.models.length)
      available.push({
        id: 'codex',
        label: 'ChatGPT · ' + (zh ? '账号' : 'Account'),
        models: account.models,
      })
    return available
  }, [settings, loggedIn, routes, account, zh])
  const filter = query.trim().toLowerCase()
  const visible = groups
    .map((group) => ({
      ...group,
      models: group.models.filter(
        (model) => !filter || (group.label + ' ' + model).toLowerCase().includes(filter),
      ),
    }))
    .filter((group) => group.models.length)

  const current = settings ? aiModelPickerSelection(settings) : null
  const sameGroup = (g: { id: string; endpoint?: string | undefined }) =>
    settings?.accountProvider
      ? settings.accountProvider === g.id
      : g.id === current?.provider && (g.id !== 'custom' || g.endpoint === current?.endpoint)
  const currentUsable = groups.some(sameGroup)

  const toggle = () => {
    if (!open) {
      setQuery('')
      setPickError(false)
      setAccount(undefined)
      const rect = chipRef.current?.getBoundingClientRect()
      // the composer sits at the panel bottom: open upwards, pinned to the chip
      if (rect)
        setPopStyle({
          left: Math.max(8, Math.min(rect.left, window.innerWidth - 278)),
          bottom: window.innerHeight - rect.top + 6,
        })
    }
    setOpen((v) => !v)
  }

  const pick = async (sel: AiModelPickerSelection) => {
    if (!settings || choosing) return
    setChoosing(true)
    setPickError(false)
    try {
      if (routes && (sel.provider === 'codex' || settings.accountProvider)) {
        await routes.select(sel.provider, sel.model)
      } else {
        await bridge.setSettings(withAiModelSelection(settings, sel), settings)
      }
      refresh()
      setOpen(false)
    } catch {
      setPickError(true)
    } finally {
      setChoosing(false)
    }
  }

  const manage = () => {
    setOpen(false)
    void bridge.openModelSettings?.()
  }

  if (!settings) return null

  const chipText = settings.accountProvider
      ? settings.accountProvider === 'codex'
        ? ['ChatGPT', settings.accountModel || account?.current].filter(Boolean).join(' · ')
        : 'Claude'
      : currentUsable && current
        ? current.model || (groups.find(sameGroup)?.label ?? '')
        : strings.choose

  return (
    <>
      <div
        className="ai-model-picker"
        onKeyDown={(e) => {
          if (e.key === 'Escape' && open) {
            e.stopPropagation()
            setOpen(false)
            chipRef.current?.focus()
          }
        }}
      >
        <button
          ref={chipRef}
          type="button"
          className={`ai-model-chip${open ? ' open' : ''}`}
          onClick={toggle}
          aria-haspopup="listbox"
          aria-expanded={open}
          data-tip={`${strings.title}: ${chipText}`}
          aria-label={`${strings.title}: ${chipText}`}
        >
          {!settings.accountProvider && currentUsable && current && (
            <ProviderLogo id={current.provider} />
          )}
          <span className="ai-model-chip-text">{chipText}</span>
          <svg
            className="ai-model-chip-caret"
            width="10"
            height="10"
            viewBox="0 0 10 10"
            aria-hidden
          >
            <path
              d="M2 6.5 5 3.5l3 3"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.4"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
        {open && (
          <div
            ref={popRef}
            className="ai-model-pop"
            role="listbox"
            aria-label={strings.title}
            style={popStyle}
          >
            {(groups.reduce((n, g) => n + g.models.length, 0) > 10 || query) && (
              <input
                className="ai-quick-filter"
                type="search"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder={zh ? '搜索已选模型' : 'Search selected models'}
                aria-label={zh ? '搜索已选模型' : 'Search selected models'}
              />
            )}
            <div className="ai-model-pop-list">
              {!visible.length && (
                <div className="ai-model-group-head">
                  {filter
                    ? zh
                      ? '没有匹配的模型'
                      : 'No matches'
                    : zh
                      ? '请在设置中勾选模型'
                      : 'Choose models in Settings'}
                </div>
              )}
              {pickError && (
                <div role="alert" className="office-effort-error">
                  {zh ? '切换失败，请检查连接后重试。' : 'Could not switch. Check the connection.'}
                </div>
              )}
              {visible.map((g) => (
                <div key={g.endpoint ? `${g.id}:${g.endpoint}` : g.id} className="ai-model-group">
                  <div className="ai-model-group-head">
                    {g.id !== 'codex' && <ProviderLogo id={g.id} />}
                    <span>{g.label}</span>
                  </div>
                  {(g.models.length > 0 ? g.models : ['']).map((m) => {
                    const selected =
                      sameGroup(g) &&
                      (g.id === 'codex'
                        ? settings.accountModel || account?.current
                        : current?.model) === m
                    return (
                      <button
                        key={`${g.id}:${g.endpoint ?? ''}:${m}`}
                        type="button"
                        disabled={choosing}
                        role="option"
                        aria-selected={selected}
                        className={`ai-model-item${selected ? ' selected' : ''}`}
                        onClick={() => pick({ provider: g.id, endpoint: g.endpoint, model: m })}
                      >
                        <span className="ai-model-item-text">{m || g.label}</span>
                        {selected && (
                          <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden>
                            <path
                              d="M2.5 6.5 5 9l4.5-6"
                              fill="none"
                              stroke="currentColor"
                              strokeWidth="1.6"
                              strokeLinecap="round"
                              strokeLinejoin="round"
                            />
                          </svg>
                        )}
                      </button>
                    )
                  })}
                </div>
              ))}
            </div>
            {bridge.openModelSettings && (
              <button type="button" className="ai-model-item ai-model-manage" onClick={manage}>
                <svg
                  width="14"
                  height="14"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  aria-hidden
                >
                  <circle cx="12" cy="12" r="3" />
                  <path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z" />
                </svg>
                <span className="ai-model-item-text">{strings.manage}</span>
              </button>
            )}
          </div>
        )}
      </div>
      {bridge.accountEffort && (
        <ComposerEffort
          settings={settings}
          lang={lang}
          bridge={{ ...bridge, accountEffort: bridge.accountEffort }}
        />
      )}
    </>
  )
}

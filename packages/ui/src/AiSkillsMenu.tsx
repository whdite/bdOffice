import React, {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react'
import { createPortal } from 'react-dom'
import type { Lang } from '@genoffice/i18n'
import {
  skillDisplayTitle,
  skillDisplayDescription,
  type SkillPresentationEntry,
} from '@genoffice/agent-core'
import { AI_SKILLS_LABELS } from './strings-ai-skills'
import { useDismissablePopover } from './popover-dismiss'
import './ai-skills.css'

/** one installed skill as the menu shows it */
export type AiSkillsMenuEntry = SkillPresentationEntry

type SkillLoader = () => Promise<readonly AiSkillsMenuEntry[]>
type TitleMap = ReadonlyMap<string, string>
const emptyTitles: TitleMap = new Map()
const titlesByLanguage = new Map<Lang, TitleMap>()
const titleListeners = new Set<() => void>()
const pendingTitleLoads = new Map<Lang, Promise<readonly AiSkillsMenuEntry[]>>()

function subscribeTitles(listener: () => void): () => void {
  titleListeners.add(listener)
  return () => titleListeners.delete(listener)
}

function loadSkillLabels(
  lang: Lang,
  listSkills: SkillLoader,
): Promise<readonly AiSkillsMenuEntry[]> {
  const pending = pendingTitleLoads.get(lang)
  if (pending) return pending
  const request = Promise.resolve()
    .then(listSkills)
    .then((skills) => {
      titlesByLanguage.set(
        lang,
        new Map(skills.map((skill) => [skill.name, skillDisplayTitle(skill)])),
      )
      for (const listener of titleListeners) listener()
      return skills
    })
    .finally(() => pendingTitleLoads.delete(lang))
  pendingTitleLoads.set(lang, request)
  return request
}

/** Every composer renderer shares one installed title lookup per language. */
function useSkillTitles(lang: Lang, names: readonly string[], listSkills?: SkillLoader): TitleMap {
  const titles = useSyncExternalStore(
    subscribeTitles,
    () => titlesByLanguage.get(lang) ?? emptyTitles,
    () => emptyTitles,
  )
  const loaderRef = useRef(listSkills)
  loaderRef.current = listSkills
  useEffect(() => {
    if (names.length && loaderRef.current && !titlesByLanguage.has(lang))
      void loadSkillLabels(lang, loaderRef.current).catch(() => {})
  }, [lang, names.length])
  return titles
}

/**
 * The composer "+" menu: add a file, or attach one or more installed skills
 * to the next message. Two levels, drilled in place rather than flown out —
 * the AI panel is a narrow sidebar with no room beside the menu.
 *
 * Nothing here loads a skill into the conversation on its own. A skill's text
 * only reaches the model when the user picks it here and sends.
 */
export function AiSkillsMenu({
  lang,
  listSkills,
  selected,
  onToggle,
  onAddFile,
  onManage,
}: {
  readonly lang: Lang
  /** called when the skills page opens, so a fresh install shows up without a reload */
  readonly listSkills: () => Promise<readonly AiSkillsMenuEntry[]>
  readonly selected: readonly string[]
  readonly onToggle: (name: string) => void
  /** absent in apps that take no attachments: the menu then opens on the skills page */
  readonly onAddFile?: (() => void) | undefined
  /** absent when there is no settings page to jump to */
  readonly onManage?: (() => void) | undefined
}): React.JSX.Element {
  const strings = AI_SKILLS_LABELS[lang]
  const [open, setOpen] = useState(false)
  const [page, setPage] = useState<'root' | 'skills'>('root')
  const [skills, setSkills] = useState<readonly AiSkillsMenuEntry[] | null>(null)
  const [query, setQuery] = useState('')
  const [popStyle, setPopStyle] = useState<React.CSSProperties>({})
  const btnRef = useRef<HTMLButtonElement | null>(null)
  const popRef = useRef<HTMLDivElement | null>(null)
  const searchRef = useRef<HTMLInputElement | null>(null)

  const close = useCallback(() => setOpen(false), [])
  useDismissablePopover(open, close, { inside: () => [btnRef.current, popRef.current] })

  const loaderRef = useRef(listSkills)
  loaderRef.current = listSkills
  const showSkills = useCallback(() => {
    setPage('skills')
    setQuery('')
    setSkills(null)
  }, [])
  useEffect(() => {
    if (!open || page !== 'skills') return
    let current = true
    setSkills(null)
    void loadSkillLabels(lang, loaderRef.current)
      .then((list) => {
        if (current) setSkills(list)
      })
      .catch(() => {
        if (current) setSkills([])
      })
    return () => {
      current = false
    }
  }, [open, page, lang])

  const toggle = () => {
    if (!open) {
      if (onAddFile) setPage('root')
      else showSkills()
    }
    setOpen((v) => !v)
  }

  useLayoutEffect(() => {
    if (!open) return
    const place = () => {
      const rect = btnRef.current?.getBoundingClientRect()
      if (!rect) return
      const width = Math.max(1, Math.min(280, window.innerWidth - 16))
      setPopStyle({
        width,
        boxSizing: 'border-box',
        left: Math.max(8, Math.min(rect.left, window.innerWidth - width - 8)),
        bottom: Math.max(8, window.innerHeight - rect.top + 6),
        maxHeight: Math.max(1, Math.min(420, rect.top - 12)),
      })
    }
    place()
    window.addEventListener('resize', place)
    window.addEventListener('scroll', place, true)
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(place)
    if (btnRef.current) observer?.observe(btnRef.current)
    return () => {
      window.removeEventListener('resize', place)
      window.removeEventListener('scroll', place, true)
      observer?.disconnect()
    }
  }, [open, page])

  useEffect(() => {
    if (open && page === 'skills') searchRef.current?.focus()
  }, [open, page])

  const shown = useMemo(() => {
    if (!skills) return null
    const q = query.trim().toLowerCase()
    if (!q) return skills
    return skills.filter((s) =>
      [s.name, s.description, skillDisplayTitle(s), skillDisplayDescription(s)].some((value) =>
        value.toLowerCase().includes(q),
      ),
    )
  }, [skills, query])

  return (
    <div className="ai-plus">
      <button
        ref={btnRef}
        type="button"
        className={`ai-plus-btn${open ? ' open' : ''}${selected.length > 0 ? ' has-skills' : ''}`}
        onClick={toggle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={strings.addTitle}
        data-tip={strings.addTitle}
      >
        <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden>
          <path
            d="M7 1.5v11M1.5 7h11"
            stroke="currentColor"
            strokeWidth="1.6"
            strokeLinecap="round"
          />
        </svg>
      </button>
      {open &&
        createPortal(
          <div ref={popRef} className="ai-plus-pop" role="menu" style={popStyle}>
            {page === 'root' ? (
              <>
                <button
                  type="button"
                  className="ai-plus-item"
                  role="menuitem"
                  onClick={() => {
                    setOpen(false)
                    onAddFile?.()
                  }}
                >
                  <ClipIcon />
                  <span className="ai-plus-item-text">{strings.addFile}</span>
                </button>
                <div className="ai-plus-sep" />
                <button type="button" className="ai-plus-item" role="menuitem" onClick={showSkills}>
                  <PenIcon />
                  <span className="ai-plus-item-text">{strings.skills}</span>
                  <Chevron />
                </button>
              </>
            ) : (
              <>
                <div className="ai-plus-search-row">
                  {onAddFile && (
                    <button
                      type="button"
                      className="ai-plus-back"
                      onClick={() => setPage('root')}
                      aria-label={strings.back}
                      data-tip={strings.back}
                    >
                      <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden>
                        <path
                          d="M7.5 2L3.5 6l4 4"
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.5"
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        />
                      </svg>
                    </button>
                  )}
                  <input
                    ref={searchRef}
                    className="ai-plus-search"
                    value={query}
                    placeholder={strings.searchPlaceholder}
                    onChange={(e) => setQuery(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Escape') setOpen(false)
                    }}
                  />
                </div>
                <div className="ai-plus-list" role="group" aria-label={strings.skills}>
                  {shown && shown.length === 0 && (
                    <div className="ai-plus-empty">
                      {skills?.length ? strings.noMatch : strings.noSkills}
                    </div>
                  )}
                  {shown?.map((s) => {
                    const on = selected.includes(s.name)
                    return (
                      <button
                        key={s.name}
                        type="button"
                        role="menuitemcheckbox"
                        aria-checked={on}
                        className={`ai-plus-skill${on ? ' on' : ''}`}
                        onClick={() => onToggle(s.name)}
                        title={skillDisplayDescription(s)}
                      >
                        <span className="ai-plus-avatar" aria-hidden>
                          {skillDisplayTitle(s).slice(0, 1).toUpperCase()}
                        </span>
                        <span className="ai-plus-skill-text">
                          <span className="ai-plus-skill-name">{skillDisplayTitle(s)}</span>
                          <span className="ai-plus-skill-desc">{skillDisplayDescription(s)}</span>
                        </span>
                        {on && (
                          <svg
                            className="ai-plus-check"
                            width="14"
                            height="14"
                            viewBox="0 0 14 14"
                            aria-hidden
                          >
                            <path
                              d="M2.5 7.5l3 3 6-6.5"
                              fill="none"
                              stroke="currentColor"
                              strokeWidth="1.8"
                              strokeLinecap="round"
                              strokeLinejoin="round"
                            />
                          </svg>
                        )}
                      </button>
                    )
                  })}
                </div>
                {onManage && (
                  <button
                    type="button"
                    className="ai-plus-item ai-plus-manage"
                    role="menuitem"
                    onClick={() => {
                      setOpen(false)
                      onManage()
                    }}
                  >
                    <GearIcon />
                    <span className="ai-plus-item-text">{strings.manage}</span>
                  </button>
                )}
              </>
            )}
          </div>,
          document.body,
        )}
    </div>
  )
}

/** Chips for the skills attached to the draft (removable) or echoed on a sent bubble. */
export function AiSkillChips({
  lang,
  names,
  onRemove,
  listSkills,
}: {
  readonly lang: Lang
  readonly names: readonly string[]
  readonly listSkills?: SkillLoader | undefined
  readonly onRemove?: ((name: string) => void) | undefined
}): React.JSX.Element | null {
  const strings = AI_SKILLS_LABELS[lang]
  const titles = useSkillTitles(lang, names, listSkills)
  if (names.length === 0) return null
  return (
    <div
      className={`ai-skill-chips${onRemove ? '' : ' ai-skill-chips-sent'}`}
      aria-label={strings.attachedTitle}
    >
      {names.map((name) => (
        <span
          key={name}
          className="ai-skill-chip"
          title={titles.get(name) ?? name}
          data-skill-id={name}
        >
          <PenIcon />
          <span className="ai-skill-chip-name">{titles.get(name) ?? name}</span>
          {onRemove && (
            <button
              type="button"
              className="ai-skill-chip-remove"
              onClick={() => onRemove(name)}
              aria-label={strings.removeTitle}
              data-tip={strings.removeTitle}
            >
              <svg width="10" height="10" viewBox="0 0 10 10" aria-hidden>
                <path
                  d="M2 2l6 6M8 2l-6 6"
                  stroke="currentColor"
                  strokeWidth="1.5"
                  strokeLinecap="round"
                />
              </svg>
            </button>
          )}
        </span>
      ))}
    </div>
  )
}

function ClipIcon() {
  return (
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
      <path d="M21.4 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48" />
    </svg>
  )
}

function PenIcon() {
  return (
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
      <path d="M12 20h9" />
      <path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z" />
    </svg>
  )
}

function GearIcon() {
  return (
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
  )
}

function Chevron() {
  return (
    <svg className="ai-plus-chevron" width="10" height="10" viewBox="0 0 10 10" aria-hidden>
      <path
        d="M3.5 2l3 3-3 3"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

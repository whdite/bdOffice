import { useCallback, useEffect, useId, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { createPortal } from 'react-dom'
import {
  ArrowUpload16Regular,
  BookOpen16Regular,
  Briefcase20Regular,
  Calculator20Regular,
  Checkmark16Regular,
  DataBarVertical20Regular,
  Dismiss20Regular,
  Document20Regular,
  Filter16Regular,
  FolderOpen16Regular,
  HatGraduation20Regular,
  Megaphone20Regular,
  People20Regular,
  PuzzlePiece20Regular,
  Scales20Regular,
  Search16Regular,
} from '@fluentui/react-icons'
import { Markdown } from '@genoffice/ui'
import '@genoffice/ui/markdown.css'
import { useModalFocus } from './use-modal-focus'
import { useI18n, type StringKey, type TFunc } from './locale'
import { settingsCopy } from './settings-copy'
import {
  installedSkillPresentation,
  type FoundSkill,
  type RecommendedSkill,
} from '../../shared/found-skill'
import './settings-skills.css'

/**
 * The skills the user installed into GenOffice.
 *
 * Only GenOffice's own folder is listed. A skill gets in one way: the user
 * picks a folder or a zip and presses Import. Nothing on this screen runs
 * anything.
 */

const api = () => window.aiOfficeIntegrations

type Notice = { kind: 'done' | 'removed'; name: string } | { kind: 'failed'; reason: string }

export function FoundSkills({ t }: { t: TFunc }) {
  const copy = settingsCopy(useI18n().lang)
  const lock = useRef(false)
  const [loadError, setLoadError] = useState(false)
  const [skills, setSkills] = useState<FoundSkill[] | null>(null)
  const [recommended, setRecommended] = useState<RecommendedSkill[]>([])
  const [busy, setBusy] = useState(false)
  const [notice, setNotice] = useState<Notice | null>(null)
  const [category, setCategory] = useState<Category | 'all'>('all')
  const [section, setSection] = useState<Section | null>(null)
  const [query, setQuery] = useState('')
  const libraryId = useId()

  const load = useCallback(async () => {
    setLoadError(false)
    try {
      let catalogUnavailable = false
      // the method itself is checked, not just the bridge: a preload from before
      // this feature was added goes on answering with a partial object
      const [found, offered] = await Promise.all([
        api()?.listSkills?.(),
        Promise.resolve()
          .then(() => api()?.listRecommendedSkills?.())
          .catch(() => {
            catalogUnavailable = true
            return undefined
          }),
      ])
      if (!found) throw new Error('skills_unavailable')
      setSkills(found)
      setLoadError(catalogUnavailable)
      if (offered) setRecommended(offered)
      // decided once from the first complete answer: with nothing installed the
      // catalog is the useful screen, and installing from it must not flip the view
      setSection((cur) => cur ?? (found.length === 0 && offered?.length ? 'recommended' : 'mine'))
    } catch {
      setLoadError(true)
    }
  }, [])

  useEffect(() => {
    void load()
  }, [load])

  const doImport = async (run: (() => Promise<FoundSkill | null>) | undefined, title?: string) => {
    if (lock.current || !run) return
    lock.current = true
    setBusy(true)
    setNotice(null)
    try {
      const skill = await run()
      if (!skill) return
      setNotice({ kind: 'done', name: title || skill.name })
      await load()
    } catch (e) {
      setNotice({ kind: 'failed', reason: e instanceof Error ? e.message : String(e) })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const doRemove = async (skill: FoundSkill, title: string) => {
    if (lock.current || !window.confirm(t('intgSkillsRemoveConfirm', { name: title }))) return
    lock.current = true
    setBusy(true)
    setNotice(null)
    try {
      if (!api()?.removeSkill) throw new Error(copy.loadFailed)
      await api().removeSkill!(skill.name)
      setNotice({ kind: 'removed', name: title })
      await load()
    } catch (e) {
      setNotice({ kind: 'failed', reason: e instanceof Error ? e.message : String(e) })
    } finally {
      lock.current = false
      setBusy(false)
    }
  }

  const doInstall = (skill: RecommendedSkill) =>
    doImport(
      () => api()?.installRecommendedSkill?.(skill.name) ?? Promise.resolve(null),
      skill.title,
    )

  const loadNotice = (
    <div className="set-field-desc" role={loadError ? 'alert' : 'status'}>
      {loadError ? copy.loadFailed : copy.loading}
      {loadError && (
        <button className="set-btn" onClick={() => void load()}>
          {copy.retry}
        </button>
      )}
    </div>
  )
  if (!skills)
    return (
      <>
        <h3 className="set-pane-title">{t('setSecSkills')}</h3>
        {loadNotice}
      </>
    )

  const categories = CATEGORY_ORDER.filter((c) =>
    recommended.some((skill) => categoryOf(skill) === c),
  )
  const hasCatalog = recommended.length > 0
  const shown = hasCatalog ? (section ?? 'mine') : 'mine'
  const currentCategory = category !== 'all' && categories.includes(category) ? category : 'all'
  const catalog = new Map(recommended.map((skill) => [skill.name, skill]))
  const source = shown === 'recommended' ? recommended : skills
  const needle = query.trim().toLocaleLowerCase()
  const rows = source.flatMap((skill) => {
    const offered = catalog.get(skill.name)
    const presentation = shown === 'recommended' || offered?.matchesInstalled ? offered : undefined
    if (
      shown === 'recommended' &&
      currentCategory !== 'all' &&
      offered &&
      categoryOf(offered) !== currentCategory
    )
      return []
    const { title, description } =
      shown === 'recommended'
        ? {
            title: offered?.title || skill.name,
            description: offered?.description ?? skill.description,
          }
        : installedSkillPresentation(skill, offered)
    if (
      needle &&
      ![title, skill.name, description].some((v) => v.toLocaleLowerCase().includes(needle))
    )
      return []
    return [
      {
        skill,
        offered,
        title,
        description,
        category: presentation ? categoryOf(presentation) : ('other' as Category),
      },
    ]
  })
  function selectSection(next: Section) {
    if (next !== shown) setQuery('')
    setSection(next)
  }
  const tabId = (s: Section) => libraryId + '-' + s
  const sectionTab = (s: Section, label: string) => (
    <button
      key={s}
      type="button"
      role="tab"
      id={tabId(s)}
      tabIndex={s === shown ? 0 : -1}
      aria-selected={s === shown}
      aria-controls={libraryId + '-panel'}
      className={s === shown ? 'set-intg-seg active' : 'set-intg-seg'}
      onClick={() => selectSection(s)}
      onKeyDown={(event) => {
        if (!['ArrowRight', 'ArrowLeft', 'Home', 'End'].includes(event.key)) return
        event.preventDefault()
        const next =
          event.key === 'Home'
            ? 'mine'
            : event.key === 'End'
              ? 'recommended'
              : s === 'mine'
                ? 'recommended'
                : 'mine'
        selectSection(next)
        document.getElementById(tabId(next))?.focus()
      }}
    >
      {label}
    </button>
  )
  const feedback = busy
    ? copy.working
    : notice?.kind === 'failed'
      ? t('intgSkillsImportFailed', { reason: notice.reason })
      : notice
        ? t(notice.kind === 'done' ? 'intgSkillsImportDone' : 'intgSkillsRemoved', {
            name: notice.name,
          })
        : ''
  const feedbackNode = feedback && (
    <p className="skill-library-notice" role={notice?.kind === 'failed' ? 'alert' : 'status'}>
      {busy && <span className="set-ai-spin" aria-hidden="true" />}
      {feedback}
    </p>
  )

  return (
    <section className="skill-library" aria-labelledby={libraryId + '-title'}>
      <header className="skill-library-header">
        <h3 className="set-pane-title" id={libraryId + '-title'}>
          {t('setSecSkills')}
        </h3>
        <div className="skill-library-actions">
          <button
            type="button"
            className="set-btn"
            disabled={busy}
            title={t('intgSkillsImportZipTitle')}
            onClick={() =>
              void doImport(
                () =>
                  api()?.importSkillZip?.(t('intgSkillsImportZipTitle')) ?? Promise.resolve(null),
              )
            }
          >
            <ArrowUpload16Regular aria-hidden="true" />
            {t('intgSkillsImportZip')}
          </button>
          <button
            type="button"
            className="set-btn"
            disabled={busy}
            title={t('intgSkillsImportFolderTitle')}
            onClick={() =>
              void doImport(
                () =>
                  api()?.importSkillFolder?.(t('intgSkillsImportFolderTitle')) ??
                  Promise.resolve(null),
              )
            }
          >
            <FolderOpen16Regular aria-hidden="true" />
            {t('intgSkillsImportFolder')}
          </button>
        </div>
      </header>
      <p className="skill-library-intro">{t('intgSkillsDesc')}</p>
      {loadError && loadNotice}

      {hasCatalog ? (
        <div className="skill-library-sections" role="tablist" aria-label={t('setSecSkills')}>
          {sectionTab('mine', `${t('intgSkillsMine')} (${skills.length})`)}
          {sectionTab('recommended', t('intgSkillsRecommended'))}
        </div>
      ) : (
        <h4 className="skill-library-single-title">
          {t('intgSkillsMine')} ({skills.length})
        </h4>
      )}

      <div
        id={libraryId + '-panel'}
        role={hasCatalog ? 'tabpanel' : undefined}
        aria-labelledby={hasCatalog ? tabId(shown) : undefined}
      >
        {source.length > 0 && (
          <div className="skill-library-tools">
            <label className="skill-library-search">
              <Search16Regular aria-hidden="true" />
              <input
                type="search"
                aria-label={t('intgSkillsSearch')}
                placeholder={t('intgSkillsSearch')}
                value={query}
                onChange={(event) => setQuery(event.target.value)}
              />
            </label>
            {shown === 'recommended' && (
              <label className="skill-library-category" title={t('filterAria')}>
                <Filter16Regular aria-hidden="true" />
                <select
                  aria-label={t('filterAria')}
                  value={currentCategory}
                  onChange={(event) => setCategory(event.target.value as Category | 'all')}
                >
                  <option value="all">{t('intgSkillsCatAll')}</option>
                  {categories.map((c) => (
                    <option key={c} value={c}>
                      {t(CATEGORY_LABELS[c])}
                    </option>
                  ))}
                </select>
              </label>
            )}
          </div>
        )}
        {feedbackNode}
        {rows.length ? (
          <div className="set-skill-grid">
            {rows.map(({ skill, offered, title, description, category: group }) => (
              <SkillRow
                key={skill.path}
                t={t}
                skill={skill}
                title={title}
                description={description}
                category={group}
                categoryLabel={
                  shown === 'recommended' && currentCategory === 'all'
                    ? t(CATEGORY_LABELS[group])
                    : undefined
                }
                feedback={feedbackNode}
                action={
                  shown === 'mine' ? (
                    <button
                      type="button"
                      className="set-btn skill-remove"
                      disabled={busy}
                      onClick={() => void doRemove(skill, title)}
                    >
                      {t('intgSkillsRemove')}
                    </button>
                  ) : (
                    offered &&
                    (offered.state === 'installed' ? (
                      <span className="skill-installed">
                        <Checkmark16Regular aria-hidden="true" />
                        {t('intgSkillsInstalledTag')}
                      </span>
                    ) : (
                      <button
                        type="button"
                        className="set-btn skill-install"
                        disabled={busy}
                        onClick={() => void doInstall(offered)}
                      >
                        {offered.state === 'outdated'
                          ? t('intgSkillsUpdate')
                          : t('intgSkillsInstall')}
                      </button>
                    ))
                  )
                }
              />
            ))}
          </div>
        ) : (
          <div className="skill-library-empty" role="status">
            <PuzzlePiece20Regular aria-hidden="true" />
            <p>{source.length ? t('cloudNoResults') : t('intgSkillsEmpty')}</p>
            {needle && (
              <button type="button" className="set-btn" onClick={() => setQuery('')}>
                {t('searchClear')}
              </button>
            )}
          </div>
        )}
      </div>
    </section>
  )
}

const CATEGORY_ORDER = [
  'office',
  'business',
  'data',
  'finance',
  'hr',
  'legal',
  'marketing',
  'education',
  'other',
] as const
type Category = (typeof CATEGORY_ORDER)[number]
type Section = 'mine' | 'recommended'

const CATEGORY_LABELS: Record<Category, StringKey> = {
  office: 'intgSkillsCatOffice',
  business: 'intgSkillsCatBusiness',
  data: 'intgSkillsCatData',
  finance: 'intgSkillsCatFinance',
  hr: 'intgSkillsCatHr',
  legal: 'intgSkillsCatLegal',
  marketing: 'intgSkillsCatMarketing',
  education: 'intgSkillsCatEducation',
  other: 'intgSkillsCatOther',
}

function categoryOf(s: RecommendedSkill): Category {
  return (CATEGORY_ORDER as readonly string[]).includes(s.category)
    ? (s.category as Category)
    : 'other'
}

const CATEGORY_ICONS = {
  office: Document20Regular,
  business: Briefcase20Regular,
  data: DataBarVertical20Regular,
  finance: Calculator20Regular,
  hr: People20Regular,
  legal: Scales20Regular,
  marketing: Megaphone20Regular,
  education: HatGraduation20Regular,
  other: PuzzlePiece20Regular,
} satisfies Record<Category, typeof Document20Regular>

function SkillIcon({ category }: { category: Category }) {
  const Icon = CATEGORY_ICONS[category]
  return (
    <span className="set-skill-icon" data-category={category} aria-hidden="true">
      <Icon />
    </span>
  )
}

function SkillRow({
  t,
  skill,
  title,
  description,
  category,
  categoryLabel,
  feedback,
  action,
}: {
  t: TFunc
  skill: FoundSkill
  title: string
  description: string
  category: Category
  categoryLabel?: string
  feedback: ReactNode
  action?: ReactNode
}) {
  const [body, setBody] = useState<string | null>(null)
  const [reading, setReading] = useState(false)
  const [readError, setReadError] = useState(false)
  const [open, setOpen] = useState(false)

  const show = async () => {
    setOpen(true)
    if (body !== null || reading) return
    setReading(true)
    setReadError(false)
    try {
      const text = await api()?.skillBody?.(skill.path)
      if (typeof text !== 'string') throw new Error('skill_body_unavailable')
      setBody(text)
    } catch {
      setReadError(true)
    } finally {
      setReading(false)
    }
  }

  return (
    <article className="set-skill-card">
      <div className="set-skill-head">
        <SkillIcon category={category} />
        <div className="set-skill-text">
          <h4 className="set-skill-name" title={title}>
            {title}
          </h4>
          {categoryLabel && <span className="set-skill-category">{categoryLabel}</span>}
        </div>
      </div>
      {description && <p className="set-skill-desc">{description}</p>}
      <div className="set-skill-foot">
        <button
          type="button"
          className="set-skill-details"
          aria-haspopup="dialog"
          onClick={() => void show()}
        >
          <BookOpen16Regular aria-hidden="true" />
          {t('intgSkillsRead')}
        </button>
        {action && <div className="set-skill-action">{action}</div>}
      </div>
      {open && (
        <SkillDetail
          t={t}
          skill={skill}
          title={title}
          description={description}
          category={category}
          body={body}
          readError={readError}
          retry={() => void show()}
          feedback={feedback}
          action={action}
          onClose={() => setOpen(false)}
        />
      )}
    </article>
  )
}

/** SKILL.md without its YAML front matter: name and description are shown above it */
export function skillInstructions(body: string): string {
  return body.replace(/^\uFEFF?---\r?\n[\s\S]*?\r?\n---[ \t]*(?:\r?\n|$)/, '').trim()
}

/** A skill's own page: name, description and its rendered instructions, over Settings. */
function SkillDetail({
  t,
  skill,
  title,
  description,
  category,
  body,
  readError,
  retry,
  feedback,
  action,
  onClose,
}: {
  t: TFunc
  skill: FoundSkill
  title: string
  description: string
  category: Category
  /** null while the instructions are loading */
  body: string | null
  readError: boolean
  retry(): void
  feedback: ReactNode
  action?: ReactNode
  onClose: () => void
}) {
  const cardRef = useRef<HTMLDivElement>(null)
  const closeRef = useRef<HTMLButtonElement>(null)
  const titleId = useId()
  const labels = settingsCopy(useI18n().lang)
  const [copied, setCopied] = useState(false)
  const [copyError, setCopyError] = useState(false)
  useModalFocus(cardRef, closeRef, onClose)
  const text = body === null ? null : skillInstructions(body)

  useEffect(() => {
    if (!copied) return
    const timer = setTimeout(() => setCopied(false), 1500)
    return () => clearTimeout(timer)
  }, [copied])

  const copy = async () => {
    if (!text) return
    setCopyError(false)
    try {
      await navigator.clipboard.writeText(text)
      setCopied(true)
    } catch {
      setCopyError(true)
    }
  }

  return createPortal(
    <div className="modal-overlay skill-detail-overlay" onClick={onClose}>
      <div
        ref={cardRef}
        className="skill-detail"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        onClick={(e) => e.stopPropagation()}
      >
        <header className="skill-detail-head">
          <SkillIcon category={category} />
          <div className="skill-detail-identity">
            <h3 id={titleId} className="skill-detail-title">
              {title}
            </h3>
            {skill.name !== title && <code>{skill.name}</code>}
          </div>
          <button
            ref={closeRef}
            type="button"
            className="skill-detail-close"
            onClick={onClose}
            aria-label={t('skillDetailClose')}
          >
            <Dismiss20Regular aria-hidden="true" />
          </button>
        </header>
        <div
          className="skill-detail-body"
          // a scroll region keyboard users can reach and scroll
          tabIndex={0}
          role="region"
          aria-labelledby={titleId}
          aria-busy={text === null && !readError}
        >
          {description && <p className="skill-detail-desc">{description}</p>}
          {readError ? (
            <p className="skill-library-notice" role="alert">
              {labels.loadFailed}{' '}
              <button type="button" className="set-btn" onClick={retry}>
                {labels.retry}
              </button>
            </p>
          ) : text ? (
            <Markdown text={text} />
          ) : (
            <span className="skill-detail-empty">
              {text === null ? t('skillDetailLoading') : t('skillDetailEmpty')}
            </span>
          )}
        </div>
        <footer className="skill-detail-foot">
          {feedback}
          {copyError && (
            <p className="skill-library-notice" role="alert">
              {labels.copyFailed}
            </p>
          )}
          <button type="button" className="set-btn" disabled={!text} onClick={() => void copy()}>
            {copied ? t('loginCopied') : t('skillDetailCopy')}
          </button>
          {action && <div className="set-skill-action">{action}</div>}
        </footer>
      </div>
    </div>,
    document.body,
  )
}

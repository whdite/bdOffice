import chatIcon from './assets/chat-icon.svg'
import { beginPathDrag, canDropInChat, canMoveDrag, droppedPaths, internalPaths } from './workspace-drag'
import type { HomeConversationLink, HomeConversationRequest } from '../../shared/workspace-agent-api'

declare global {
  interface Window {
    managedHomeChat?: {
      onOpen(handler: (request: HomeConversationLink) => void): () => void
      pending(): Promise<HomeConversationLink | null>
    }
  }
}
import {DocumentGlyph,WelcomeArt} from './DesktopIllustrations'
import {
  ArrowRight16Regular as GoIcon,
  ArrowUpload16Regular as UploadIcon,
  Bot20Regular as BotNavIcon,
  ChevronRight16Regular as NextNavIcon,
  Clock20Regular as RecentNavIcon,
  CompassNorthwest20Regular as LearnNavIcon,
  Folder20Regular as RailFolderIcon,
  FolderOpen20Regular as OpenFileIcon,
  PanelLeftContract20Regular as RailCollapseIcon,
  PanelLeftExpand20Regular as RailExpandIcon,
  Settings20Regular as GearNavIcon,
  Star20Regular as StarNavIcon,
} from '@fluentui/react-icons'
import {OFFER_DESKTOP_ACTION,type GuideAction} from './desktop-guide'
import {openOnboarding as startDesktopGuide} from './onboarding-copy'
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type {
  DragEvent as ReactDragEvent,
  PointerEvent as ReactPointerEvent,
  ReactElement,
} from 'react'
import appIcon from './assets/app-icon.svg'
import { DogIllustration } from './DogIllustration'
import { WorkspaceChat } from './WorkspaceChat'
import { navigationKey, setNavigationOpen, useNavigationOpen } from './navigation-disclosure'
import { BotHome } from './BotHome'
import './ai-bigdog.css'
import { FileBadge } from './file-badge'
import { placeFolderMenu } from './folder-menu-position'
import { StarPromptCard } from './StarPromptCard'
import type {
  AccountStatus,
  FolderEntry,
  FolderListing,
  FolderRoot,
  HomeApi,
  MoveConflictPolicy,
  RecentEntry,
  FileSearchHit,
  FileSearchPage,
  FileSearchRerank,
} from '../../shared/home-api'
import type { IntegrationsApi } from '../../shared/integrations-api'
import { markText } from '../../shared/text-marks'
import { useDismissablePopover, useEscapeToClose } from '@genoffice/ui'
import { fileCountLabel, visiblePageCount } from './counts'
import { useI18n } from './locale'
import {
  OPENABLE_FILE_EXTENSIONS,
  FILE_FILTER_GROUPS,
  fileCapability,
  fileCapabilityLabel,
} from '@genoffice/file-parse/file-types'
import type { I18n, StringKey } from './locale'
import { SettingsModal } from './SettingsModal'
import type { SettingsTarget } from './SettingsModal'

import { onFilesChanged } from './file-events'

import type { ProjectApi } from '@genoffice/project-store'

declare global {
  interface Window {
    aiOffice: HomeApi
    aiOfficeIntegrations: IntegrationsApi
    /** Optional: a build without the project bridge keeps the panel in memory. */
    projectApi?: ProjectApi
  }
}

/** page size of the home list; scrolling to the bottom auto-loads the next page */
const PAGE_SIZE = 50

/** greeting sublines on the home page: one is picked at random on entry */
const GREET_ASK_KEYS = [
  'greetAsk1',
  'greetAsk2',
  'greetAsk3',
  'greetAsk4',
  'greetAsk5',
  'greetAsk6',
] as const satisfies readonly StringKey[]

/* Formats the open-local card advertises. Too long for the card at any window
   width, so it ellipsizes and a hover ScreenTip carries the full list. Keep in
   sync with the main-process open-dialog filter (OPEN_DIALOG_EXTENSIONS). */
const OPEN_LOCAL_EXTENSIONS = OPENABLE_FILE_EXTENSIONS.map((ext) => '.' + ext).join(' / ')

/** hovering a collapsed folder this long while dragging expands it */
const DRAG_EXPAND_DELAY_MS = 600
/** expanded folders survive a home reload; the selection is per session */
const TREE_STATE_KEY = 'home.folderTree'
/** user-dragged sidebar width; unset keeps the stylesheet's default (genoffice#2169) */
const SIDEBAR_WIDTH_KEY = 'home.sidebarWidth'
const SIDEBAR_MIN_WIDTH = 180
const SIDEBAR_MAX_WIDTH = 480

function readSidebarWidth(): number | null {
  try {
    const n = Number(localStorage.getItem(SIDEBAR_WIDTH_KEY))
    return n >= SIDEBAR_MIN_WIDTH && n <= SIDEBAR_MAX_WIDTH ? n : null
  } catch {
    return null
  }
}

/**
 * Width of the viewport that `position: fixed` elements anchor to. The layout
 * engine owns this coordinate system, so documentElement's client rect is the
 * value to compute menu offsets from; window.innerWidth can disagree on scaled
 * Linux desktops, which pushed row menus past the window's left edge (genoffice#1946).
 */
function fixedViewportWidth(): number {
  return document.documentElement.clientWidth
}

function FolderIcon({ size = 16, open = false }: { size?: number; open?: boolean }) {
  return (
    <svg width={size} height={size} viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M1.5 4A1.5 1.5 0 0 1 3 2.5h3.1c.44 0 .85.19 1.13.52L8.4 4.4H13A1.5 1.5 0 0 1 14.5 5.9v5.6A1.5 1.5 0 0 1 13 13H3a1.5 1.5 0 0 1-1.5-1.5V4z"
        stroke="currentColor"
        strokeWidth="1.2"
        strokeLinejoin="round"
        fill={open ? 'currentColor' : 'none'}
        fillOpacity={open ? 0.12 : 0}
      />
    </svg>
  )
}

function Chevron({ open }: { open: boolean }) {
  return (
    <svg
      width="12"
      height="12"
      viewBox="0 0 12 12"
      aria-hidden="true"
      style={{ transform: open ? 'rotate(90deg)' : undefined, transition: 'transform 0.12s' }}
    >
      <path
        d="M4.5 2.5l4 3.5-4 3.5"
        stroke="currentColor"
        strokeWidth="1.3"
        strokeLinecap="round"
        fill="none"
      />
    </svg>
  )
}

function MoreDots() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
      <circle cx="3.2" cy="8" r="1.35" fill="currentColor" />
      <circle cx="8" cy="8" r="1.35" fill="currentColor" />
      <circle cx="12.8" cy="8" r="1.35" fill="currentColor" />
    </svg>
  )
}

function formatModified(mtimeMs: number, i18n: I18n): string {
  const date = new Date(mtimeMs)
  const now = new Date()
  const startOfDay = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime()
  const days = Math.round((startOfDay(now) - startOfDay(date)) / 86400000)
  if (days <= 0) {
    return `${i18n.t('today')} · ${date.toLocaleTimeString(i18n.dateLocale, { hour: '2-digit', minute: '2-digit' })}`
  }
  if (days === 1) return i18n.t('yesterday')
  return date.toLocaleDateString(i18n.dateLocale, { month: 'short', day: 'numeric' })
}

function formatSize(bytes: number): string {
  if (bytes >= 1048576) return `${(bytes / 1048576).toFixed(1)} MB`
  return `${Math.max(1, Math.round(bytes / 1024))} KB`
}

function splitPath(path: string): string[] {
  return path.split(/[\\/]/).filter(Boolean)
}

function parentDir(path: string): string {
  const parts = splitPath(path)
  return parts[parts.length - 2] ?? ''
}

function dirOf(path: string): string {
  const cut = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'))
  if (cut < 0) return path
  // keep the separator on a filesystem root ("/" or "C:\") instead of an empty or bare-drive string
  const dir = path.slice(0, cut)
  return dir === '' || /^[A-Za-z]:$/.test(dir) ? path.slice(0, cut + 1) : dir
}

function isUnder(root: string, path: string): boolean {
  if (path === root) return true
  // a root that already ends with a separator ("/" or "C:\") must not get a second one
  if (/[\\/]$/.test(root)) return path.startsWith(root)
  return path.startsWith(root + '/') || path.startsWith(root + '\\')
}

function fileName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path
}

function baseName(entry: RecentEntry): string {
  return entry.ext ? entry.name.slice(0, -(entry.ext.length + 1)) : entry.name
}

/** the root that holds `path`; the deepest one when roots nest */
function rootOf(path: string, roots: readonly FolderRoot[]): FolderRoot | null {
  let best: FolderRoot | null = null
  for (const root of roots) {
    if (isUnder(root.path, path) && (!best || root.path.length > best.path.length)) best = root
  }
  return best
}

/** "Clients / Contracts" for a file under a root; the parent folder name elsewhere */
function locationLabel(path: string, roots: readonly FolderRoot[]): string {
  const dir = dirOf(path)
  const root = rootOf(dir, roots)
  if (root) {
    if (dir === root.path) return root.name
    return splitPath(dir.slice(root.path.length)).join(' / ')
  }
  return parentDir(path)
}

/** the folders between root and `dir` (inclusive) */
function crumbsOf(root: FolderRoot, dir: string): Array<{ path: string; name: string }> {
  const crumbs = [{ path: root.path, name: root.name }]
  if (dir === root.path) return crumbs
  const sep = dir.includes('\\') && !dir.includes('/') ? '\\' : '/'
  let acc = root.path
  for (const part of splitPath(dir.slice(root.path.length))) {
    acc = `${acc}${sep}${part}`
    crumbs.push({ path: acc, name: part })
  }
  return crumbs
}

const FILTERS: { key: string; label: StringKey }[] = [
  { key: 'all', label: 'filterAll' },
  { key: 'docx', label: 'filterDocs' },
  { key: 'xlsx', label: 'filterSheets' },
  { key: 'pptx', label: 'filterSlides' },
  { key: 'pdf', label: 'filterPdf' },
  { key: 'md', label: 'filterMd' },
  { key: 'html', label: 'filterHtml' },
  { key: 'image', label: 'filterAll' },
]

/** sidebar filter keys that stand for a family of extensions (mirrors recent-files.ts) */
const FILTER_FAMILY = FILE_FILTER_GROUPS

function matchesFilter(entry: RecentEntry, filter: string): boolean {
  if (filter === 'all') return true
  return (FILTER_FAMILY[filter] ?? [filter]).includes(entry.ext)
}

/** wrap every matched fragment of a name or folder label in the shared search-hit mark */
function highlightText(text: string, needles: readonly string[]): ReactElement[] | string {
  const marks = markText(text, needles)
  if (!marks.some((m) => m.hit)) return text
  return marks.map((m, i) =>
    m.hit ? (
      <mark key={i} className="search-hit">
        {m.text}
      </mark>
    ) : (
      <span key={i}>{m.text}</span>
    ),
  )
}

/** Check glyph marking the selected sort option; invisible on the others so labels stay aligned */
function SortCheck({ visible }: { visible: boolean }): ReactElement {
  return (
    <svg
      className="cloud-sort-check"
      width="12"
      height="12"
      viewBox="0 0 16 16"
      fill="none"
      aria-hidden="true"
      style={visible ? undefined : { visibility: 'hidden' }}
    >
      <path
        d="M3 8.5L6.5 12L13 4.5"
        stroke="currentColor"
        strokeWidth="1.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

// ── Folder tree state (shared by the sidebar and the move picker) ──

interface TreeState {
  expanded: string[]
  /** the root the layout was saved for; a layout for another root is not applied */
  root: string | null
}

function readTreeState(): TreeState {
  try {
    const raw = JSON.parse(localStorage.getItem(TREE_STATE_KEY) ?? 'null') as TreeState | null
    if (raw && Array.isArray(raw.expanded)) {
      return {
        expanded: raw.expanded.filter((p): p is string => typeof p === 'string'),
        root: typeof raw.root === 'string' ? raw.root : null,
      }
    }
  } catch {
    // corrupt or absent: start collapsed
  }
  return { expanded: [], root: null }
}

function writeTreeState(state: TreeState): void {
  try {
    localStorage.setItem(TREE_STATE_KEY, JSON.stringify(state))
  } catch {
    // quota / private mode: the tree just forgets its layout
  }
}

/**
 * Lazily loaded folder listings keyed by directory. Listing a folder that is
 * already cached is a no-op; `invalidate` drops entries so the next render
 * refetches them (the main process reports changed directories via watch).
 */
function useFolderListings() {
  const [listings, setListings] = useState<ReadonlyMap<string, FolderListing>>(new Map())
  // dir → whether a reload was requested while its request was in flight (the
  // in-flight answer may predate the change, so it is fetched once more)
  const inflight = useRef(new Map<string, boolean>())

  const load = useCallback((dir: string, force = false) => {
    if (inflight.current.has(dir)) {
      if (force) inflight.current.set(dir, true)
      return
    }
    inflight.current.set(dir, false)
    void window.aiOffice
      .listFolder(dir)
      .then((listing) => {
        setListings((prev) => {
          const next = new Map(prev)
          next.set(dir, listing)
          return next
        })
      })
      .finally(() => {
        const again = inflight.current.get(dir)
        inflight.current.delete(dir)
        if (again) load(dir, true)
      })
  }, [])

  const invalidate = useCallback(
    (dirs: readonly string[]) => {
      setListings((prev) => {
        let changed = false
        const next = new Map(prev)
        for (const dir of dirs) {
          if (next.delete(dir)) changed = true
        }
        return changed ? next : prev
      })
      for (const dir of dirs) load(dir, true)
    },
    [load],
  )

  const reset = useCallback(() => setListings(new Map()), [])

  /** shown or currently loading: the folders a watch event should refresh */
  const tracked = useCallback(
    (dir: string) => listings.has(dir) || inflight.current.has(dir),
    [listings],
  )

  return { listings, load, invalidate, reset, tracked }
}

// ── Move-to-folder picker ────────────────────────────────

interface FolderPickerProps {
  roots: readonly FolderRoot[]
  /** folders the moved items already live in (greyed, not selectable) */
  currentDirs: ReadonlySet<string>
  /** folders being moved: they and their descendants cannot be targets */
  movingDirs: readonly string[]
  count: number
  onCancel: () => void
  onPick: (dir: string) => void
}

function FolderPicker({
  roots,
  currentDirs,
  movingDirs,
  count,
  onCancel,
  onPick,
}: FolderPickerProps) {
  const { t } = useI18n()
  const { listings, load } = useFolderListings()
  const [expanded, setExpanded] = useState<ReadonlySet<string>>(
    () => new Set(roots.map((r) => r.path)),
  )
  const [picked, setPicked] = useState<string | null>(null)
  const [query, setQuery] = useState('')
  const [creatingIn, setCreatingIn] = useState<string | null>(null)
  const [newName, setNewName] = useState('')

  useEffect(() => {
    for (const dir of expanded) load(dir)
  }, [expanded, load])

  useEscapeToClose(true, onCancel)

  const disabledDir = (dir: string) =>
    currentDirs.has(dir) ||
    movingDirs.some((m) => isUnder(m, dir)) ||
    rootOf(dir, roots)?.usable === false

  // Enter or blur commits, Escape cancels; the blur an unmount may fire reads
  // the edit from a ref mirrored during render, so a finished edit is a no-op
  const creatingRef = useRef<{ parent: string; name: string } | null>(null)
  creatingRef.current = creatingIn ? { parent: creatingIn, name: newName } : null
  const commitCreate = async () => {
    const pending = creatingRef.current
    creatingRef.current = null
    setCreatingIn(null)
    setNewName('')
    const parent = pending?.parent
    const name = pending?.name.trim()
    if (!parent || !name) return
    const result = await window.aiOffice.createFolder(parent, name)
    if (!result.ok) {
      window.alert(result.error ?? t('renameFailed'))
      return
    }
    load(parent, true)
    setExpanded((prev) => new Set([...prev, parent]))
    if (result.path) setPicked(result.path)
  }

  // name search flattens the tree to every loaded folder whose name matches;
  // folders not yet expanded are loaded on the fly one level at a time
  const needle = query.trim().toLowerCase()
  const renderNode = (entry: { path: string; name: string }, depth: number): ReactElement => {
    const listing = listings.get(entry.path)
    const isOpen = expanded.has(entry.path)
    const children = listing?.folders ?? []
    const disabled = disabledDir(entry.path)
    const isCurrent = currentDirs.has(entry.path)
    return (
      <li key={entry.path}>
        <div
          className={`picker-row${picked === entry.path ? ' active' : ''}${disabled ? ' disabled' : ''}`}
          style={{ paddingLeft: 8 + depth * 16 }}
          role="treeitem"
          aria-selected={picked === entry.path}
          aria-expanded={children.length > 0 ? isOpen : undefined}
          onClick={() => {
            if (!disabled) setPicked(entry.path)
          }}
          onDoubleClick={() => {
            if (!disabled) onPick(entry.path)
          }}
        >
          <button
            className="tree-chevron"
            tabIndex={-1}
            aria-hidden="true"
            style={{ visibility: listing && children.length === 0 ? 'hidden' : undefined }}
            onClick={(e) => {
              e.stopPropagation()
              setExpanded((prev) => {
                const next = new Set(prev)
                if (next.has(entry.path)) next.delete(entry.path)
                else next.add(entry.path)
                return next
              })
            }}
          >
            <Chevron open={isOpen} />
          </button>
          <FolderIcon open={isOpen} />
          <span className="picker-name">{entry.name}</span>
          {isCurrent && <span className="picker-current">{t('currentFolder')}</span>}
        </div>
        {isOpen && (
          <ul role="group">
            {children.map((child) => renderNode(child, depth + 1))}
            {creatingIn === entry.path && (
              <li>
                <div className="picker-row" style={{ paddingLeft: 8 + (depth + 1) * 16 }}>
                  <span className="tree-chevron" aria-hidden="true" />
                  <FolderIcon />
                  <input
                    className="folder-rename-input inline"
                    autoFocus
                    placeholder={t('untitledFolder')}
                    value={newName}
                    onChange={(e) => setNewName(e.target.value)}
                    onBlur={() => void commitCreate()}
                    onKeyDown={(e) => {
                      e.stopPropagation()
                      if (e.nativeEvent.isComposing) return
                      if (e.key === 'Enter') void commitCreate()
                      if (e.key === 'Escape') {
                        setCreatingIn(null)
                        setNewName('')
                      }
                    }}
                  />
                </div>
              </li>
            )}
          </ul>
        )}
      </li>
    )
  }

  const renderSearch = (): ReactElement => {
    const hits: Array<{ path: string; name: string; rel: string }> = []
    for (const listing of listings.values()) {
      for (const f of listing.folders) {
        if (f.name.toLowerCase().includes(needle)) {
          hits.push({ path: f.path, name: f.name, rel: locationLabel(f.path + '/x', roots) })
        }
        if (!listings.has(f.path)) load(f.path)
      }
    }
    hits.sort((a, b) => a.name.localeCompare(b.name))
    if (hits.length === 0) return <p className="picker-empty">{t('noMatchingFolders')}</p>
    return (
      <ul role="tree">
        {hits.map((h) => {
          const disabled = disabledDir(h.path)
          return (
            <li key={h.path}>
              <div
                className={`picker-row${picked === h.path ? ' active' : ''}${disabled ? ' disabled' : ''}`}
                role="treeitem"
                aria-selected={picked === h.path}
                onClick={() => {
                  if (!disabled) setPicked(h.path)
                }}
                onDoubleClick={() => {
                  if (!disabled) onPick(h.path)
                }}
              >
                <span className="tree-chevron" aria-hidden="true" />
                <FolderIcon />
                <span className="picker-name">{h.name}</span>
                <span className="picker-rel">{h.rel}</span>
              </div>
            </li>
          )
        })}
      </ul>
    )
  }

  return (
    <div className="modal-overlay" onClick={onCancel}>
      <div
        className="modal picker-modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('moveToFolderTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <h3>{t('moveToFolderTitle')}</h3>
        <input
          className="picker-search"
          type="search"
          placeholder={t('searchFolders')}
          value={query}
          onChange={(e) => setQuery(e.target.value)}
        />
        <div className="picker-tree">
          {needle ? (
            renderSearch()
          ) : (
            <ul role="tree">{roots.map((root) => renderNode(root, 0))}</ul>
          )}
        </div>
        <div className="modal-buttons picker-buttons">
          <button
            className="btn btn-secondary picker-new"
            onClick={() => {
              const parent = picked ?? roots.find((r) => r.usable)?.path
              if (!parent) return
              setExpanded((prev) => new Set([...prev, parent]))
              setCreatingIn(parent)
              setNewName('')
            }}
          >
            {t('newFolder')}
          </button>
          <span className="picker-spacer" />
          <button className="btn btn-secondary" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            className="btn btn-primary"
            disabled={!picked || disabledDir(picked)}
            onClick={() => {
              if (picked) onPick(picked)
            }}
          >
            {t('moveCount', { n: count })}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Same-name conflict prompt ───────────────────────────

interface ConflictPromptProps {
  names: string[]
  onChoose: (policy: MoveConflictPolicy) => void
}

function ConflictPrompt({ names, onChoose }: ConflictPromptProps) {
  const { t } = useI18n()
  useEscapeToClose(true, () => onChoose('skip'))
  return (
    <div className="modal-overlay" onClick={() => onChoose('skip')}>
      <div
        className="modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('conflictTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <h3>{t('conflictTitle')}</h3>
        <p>
          {names.length === 1
            ? t('conflictBodyOne', { name: names[0] })
            : t('conflictBodyMany', { n: names.length })}
        </p>
        {names.length > 1 && (
          <ul className="modal-file-list">
            {names.slice(0, 6).map((n) => (
              <li key={n}>{n}</li>
            ))}
            {names.length > 6 && <li>{t('deleteMoreCount', { n: names.length })}</li>}
          </ul>
        )}
        <div className="modal-buttons">
          <button className="btn btn-secondary" autoFocus onClick={() => onChoose('skip')}>
            {t('cancel')}
          </button>
          <button className="btn btn-secondary" onClick={() => onChoose('keepBoth')}>
            {t('conflictKeepBoth')}
          </button>
          <button className="btn btn-danger" onClick={() => onChoose('replace')}>
            {t('conflictReplace')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Starred-group picker ─────────────────────────────────

interface GroupPickerProps {
  /** existing group names (a group exists while it has at least one file) */
  groups: readonly string[]
  count: number
  onCancel: () => void
  /** put the files into an existing group */
  onPick: (group: string) => void
  /** create a group named `name` and put the files into it */
  onCreate: (name: string) => void
  /** take the files out of their group (back to the unfiltered list) */
  onRemove: () => void
}

/** Modal moving starred files into a named group. Deliberately minimal: no
 *  group rename/delete — a group is just a label its entries carry, and it
 *  vanishes when its last member leaves (via this dialog's remove action,
 *  an unstar, or a deleted file). */
function GroupPicker({ groups, count, onCancel, onPick, onCreate, onRemove }: GroupPickerProps) {
  const { t } = useI18n()
  const [name, setName] = useState('')

  useEscapeToClose(true, onCancel)

  const create = () => {
    const trimmed = name.trim()
    if (!trimmed) return
    setName('')
    onCreate(trimmed)
  }

  return (
    <div className="modal-overlay" onClick={onCancel}>
      <div
        className="modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('moveToGroupTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <h3>{t('moveToGroupTitle')}</h3>
        <p>{t('selectedCount', { n: count })}</p>
        {groups.length > 0 && (
          <ul className="group-picker-list">
            {groups.map((group) => (
              <li key={group}>
                <button
                  className="group-picker-row"
                  onClick={() => {
                    setName('')
                    onPick(group)
                  }}
                >
                  <FolderIcon size={16} />
                  <span className="group-picker-name">{group}</span>
                </button>
              </li>
            ))}
          </ul>
        )}
        <div className="group-picker-new">
          <input
            className="folder-rename-input"
            placeholder={t('groupNamePlaceholder')}
            value={name}
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              e.stopPropagation()
              if (e.nativeEvent.isComposing) return
              if (e.key === 'Enter') create()
            }}
          />
          <button className="btn btn-secondary" disabled={!name.trim()} onClick={create}>
            {t('newGroup')}
          </button>
        </div>
        <div className="modal-buttons">
          <button className="btn btn-secondary" onClick={onRemove}>
            {t('removeFromGroup')}
          </button>
          <button className="btn btn-secondary" autoFocus onClick={onCancel}>
            {t('cancel')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Account entry (bottom-left) ──────────────────────────
// Keep the local settings entry while allowing Home tools to open a specific section.
function AccountEntry({
  onStatusChange,
  onFileSearchSettingsChange,
  openRequest,
}: {
  onStatusChange?: (status: AccountStatus | null) => void
  onFileSearchSettingsChange?: () => void
  openRequest?: SettingsTarget | null
}) {
  const { t } = useI18n()
  const [settingsOpen, setSettingsOpen] = useState(false)
  useEffect(() => {
    if (openRequest) setSettingsOpen(true)
  }, [openRequest])
  useEffect(() => {
    onStatusChange?.({ loggedIn: false })
  }, [onStatusChange])
  return (
    <>
      <div className="account-entry">
        <button
          className="account-btn"
          onClick={() => setSettingsOpen(true)}
          aria-haspopup="dialog"
          aria-expanded={settingsOpen}
          aria-label={t('settings')}
          data-tip={t('settings')}
        >
          <span className="account-avatar" aria-hidden="true">
            <GearNavIcon/>
          </span>
          <span className="account-text">
            <span className="account-name">{t('settings')}</span>
          </span>
          <span className="account-chevron" aria-hidden="true">
            <NextNavIcon/>
          </span>
        </button>
      </div>
      {settingsOpen && (
        <SettingsModal
          initialSection={openRequest?.section}
          initialBlock={openRequest?.block}
          onClose={() => {
            setSettingsOpen(false)
            onFileSearchSettingsChange?.()
          }}
        />
      )}
    </>
  )
}

// ── Cloud (Genspark web) projects view ──────────────────

/** kind filter segments; labels shared with the recents type filter */

/** module kind → file icon extension */

/** rows revealed per "load more" step; purely client-side over the local snapshot */

function CloudProjectsView() {
  return null
}

// ── Drop-to-open overlay ────────────────────────────────

/**
 * Full-window affordance while OS files hover over Home. Purely visual — the
 * actual open is owned by the preload drop bridge (installDropOpenBridge), so
 * this overlay stays pointer-events:none and never handles events itself.
 * Visibility tracks a dragenter/dragleave depth counter: `dragover` stops
 * being delivered while the cursor is stationary (macOS), so a debounce would
 * hide the overlay mid-drag. Enter fires before the matching leave when
 * moving between elements, so the depth never dips to zero inside the window.
 */
function DropToOpenOverlay(): ReactElement | null {
  const [visible, setVisible] = useState(false)
  useEffect(() => {
    let depth = 0
    const hasFiles = (ev: DragEvent): boolean => ev.dataTransfer?.types.includes('Files') ?? false
    // NB: the preload drop bridge also listens here and cancels file drags, so
    // defaultPrevented can't discriminate anything at this layer — only zones
    // that stopPropagation (none on Home) would keep us out entirely.
    const onDragEnter = (ev: DragEvent) => {
      if (!hasFiles(ev)) return
      depth += 1
      setVisible(true)
    }
    const onDragLeave = (ev: DragEvent) => {
      if (!hasFiles(ev)) return
      depth = Math.max(0, depth - 1)
      if (depth === 0) setVisible(false)
    }
    // drop/blur reset the depth outright: leaving the window mid-drag can eat
    // a dragleave, and a stuck overlay would be worse than a re-shown one
    const onHide = () => {
      depth = 0
      setVisible(false)
    }
    window.addEventListener('dragenter', onDragEnter)
    window.addEventListener('dragleave', onDragLeave)
    window.addEventListener('drop', onHide,true)
    window.addEventListener('blur', onHide)
    return () => {
      window.removeEventListener('dragenter', onDragEnter)
      window.removeEventListener('dragleave', onDragLeave)
      window.removeEventListener('drop', onHide,true)
      window.removeEventListener('blur', onHide)
    }
  }, [])
  const { t } = useI18n()
  if (!visible) return null
  return (
    <div className="home-drop-overlay" aria-hidden="true">
      <div className="home-drop-card">
        <svg width="40" height="40" viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <path
            d="M12 3.5v11M7.5 10.5l4.5 4.5 4.5-4.5"
            stroke="currentColor"
            strokeWidth="1.6"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
          <path
            d="M4 16.5v2A1.5 1.5 0 0 0 5.5 20h13a1.5 1.5 0 0 0 1.5-1.5v-2"
            stroke="currentColor"
            strokeWidth="1.6"
            strokeLinecap="round"
          />
        </svg>
        <h2>{t('dropToOpenTitle')}</h2>
        <p>{OPEN_LOCAL_EXTENSIONS}</p>
      </div>
    </div>
  )
}

// ── Main component ──────────────────────────────────────

export function Home({ allowStarPrompt = false }: { allowStarPrompt?: boolean } = {}) {
  const i18n = useI18n()
  const { t, lang } = i18n
  // ── Paged list state (rows loaded for the current view + filter) ──
  const [entries, setEntries] = useState<RecentEntry[]>([])
  /** total count under the current view + filter (not just the loaded rows) */
  const [listTotal, setListTotal] = useState(0)
  /** sidebar Recent / Starred counts under the active type filter */
  const [navCounts, setNavCounts] = useState({ recent: 0, starred: 0 })
  const [loadingMore, setLoadingMore] = useState(false)
  const [sidebarWidth, setSidebarWidth] = useState(readSidebarWidth)
  const sidebarRef = useRef<HTMLElement>(null)
  const [view, setView] = useState<'recent' | 'starred'>('recent')
  // Genspark web projects take over the content area (like a selected folder)
  const [cloudMode, setCloudMode] = useState(false)
  // the knowledge-base ask panel takes over the content area the same way
  const [askMode, setAskMode] = useState(false)
  const [botMode, setBotMode] = useState(false)
  const [botNoticeOpen,setBotNoticeOpen]=useState(0)
  const [botEnabled, setBotEnabled] = useState(false)
  const [botAttention, setBotAttention] = useState(0)
  useEffect(() => {
    const api = window.bigDogBot
    if (!api) return
    let alive = true
    let sequence = 0
    const refresh = () => {
      const version = ++sequence
      void api.settings().then(settings => {
        if (!alive || version !== sequence) return
        setBotEnabled(settings.enabled)
        setBotAttention(settings.attention)
        if (!settings.enabled) setBotMode(false)
      }).catch(() => {})
    }
    const open = (event?:Event) => {
      if (!alive) return
      if(event)setBotNoticeOpen(0)
      setBotMode(true)
      setSelectedFolder(null)
      setAskMode(false)
      setCloudMode(false)
      refresh()
    }
    const takeOpen = () => {
      const target=api.takeDestination?api.takeDestination():api.takeOpen().then(p=>p?'home':null)
      void target.then(view=>{if(alive&&view){setBotNoticeOpen(view==='notices'?Date.now():0);open()}}).catch(()=>{})
    }
    const off = api.onChanged(refresh)
    const offOpen = api.onOpen(takeOpen)
    window.addEventListener('bigdog-bot-open', open)
    refresh()
    takeOpen()
    return () => { alive = false; off(); offOpen(); window.removeEventListener('bigdog-bot-open', open) }
  }, [])
  const [aiVisited, setAiVisited] = useState(false)
  const [requestedSession, setRequestedSession] = useState<
    HomeConversationRequest & { nonce: number }
  >()
  useEffect(() => {
    const bridge = window.managedHomeChat
    if (!bridge) return
    let alive = true
    const open = (request: HomeConversationLink) => {
      if (alive) {
        setRequestedSession({
          ...(typeof request === 'string' ? { id: request } : request),
          nonce: Date.now(),
        })
        setAiVisited(true)
        setBotMode(false)
        setAskMode(true)
        setSelectedFolder(null)
        setCloudMode(false)
      }
    }
    const off = bridge.onOpen(open)
    void bridge.pending().then((id) => {
      if (id !== null) open(id)
    })
    return () => {
      alive = false
      off()
    }
  }, [])
  const [filter, setFilter] = useState('all')
  // ── Starred groups (named buckets the Starred view can filter on) ──
  // groups that currently have at least one starred file (drives the pills)
  const [starredGroups, setStarredGroups] = useState<string[]>([])
  // the group pill filtering the Starred list; null shows every group
  const [groupFilter, setGroupFilter] = useState<string | null>(null)
  // starred rows being moved to a group (GroupPicker modal)
  const [groupPicker, setGroupPicker] = useState<string[] | null>(null)
  // ── File search (names + indexed content); active while the box has text ──
  const [searchQuery, setSearchQuery] = useState('')
  const [searchPage, setSearchPage] = useState<FileSearchPage | null>(null)
  const [rerank, setRerank] = useState<{ key: string; result: FileSearchRerank } | null>(null)
  // bumped when the Jev settings change so the current results are judged again (or the order dropped)
  const [rerankSettingsTick, setRerankSettingsTick] = useState(0)
  const [settingsRequest, setSettingsRequest] = useState<SettingsTarget | null>(null)
  const [guideDraft, setGuideDraft] = useState<{text:string;sessionId?:string}|undefined>()
  const [homePrompt, setHomePrompt] = useState('')
  const [sidebarMode, setSidebarMode] = useState<'auto' | 'expanded' | 'rail'>('auto')
  useEffect(()=>{
    const visit=(event:Event)=>{
      const {target,prompt}=(event as CustomEvent<GuideAction>).detail??{}
      if(target==='agent'){
        if(typeof prompt==='string'&&prompt.trim())setGuideDraft({text:prompt})
        launchAssistant()
      }else if(target==='bot'){
        window.dispatchEvent(new Event('bigdog-bot-open'))
      }else if(target==='skills'||target==='integrations'||target==='experiments'||target==='aiModel'){
        setSettingsRequest({section:target})
      }
    }
    window.addEventListener(OFFER_DESKTOP_ACTION,visit)
    return ()=>window.removeEventListener(OFFER_DESKTOP_ACTION,visit)
  },[])

  useEffect(
    () =>
      window.aiOffice.onOpenSettings?.((target) =>
        setSettingsRequest({ section: target.section as SettingsTarget['section'] }),
      ),
    [],
  )
  const searchInputRef = useRef<HTMLInputElement>(null)
  // IME composition: wait for the committed text instead of searching each keystroke
  const composingRef = useRef(false)
  const searchSeq = useRef(0)
  const searchActive = searchQuery.trim().length > 0
  // modified-column sort (WPS-style header popover), shared by the global and folder tables
  const [fileSort, setFileSort] = useState<'recent' | 'oldest'>('recent')
  const [fileSortMenuOpen, setFileSortMenuOpen] = useState(false)
  const fileSortRef = useRef<HTMLDivElement>(null)
  const [rowMenu, setRowMenu] = useState<string | null>(null)
  // actions cell (… button + menu) of the row whose menu is open — the dismissal guard root
  const rowMenuWrapRef = useRef<HTMLSpanElement>(null)
  const [selected, setSelected] = useState<ReadonlySet<string>>(new Set())
  const [renaming, setRenaming] = useState<{ path: string; value: string } | null>(null)
  const [confirmDelete, setConfirmDelete] = useState<string[] | null>(null)
  // unavailable recent entry (missing flag) the user clicked — offer list removal
  const [confirmMissing, setConfirmMissing] = useState<RecentEntry | null>(null)
  // name in the greeting; omitted when logged out
  const [accountName, setAccountName] = useState('')
  // Genspark Projects is web-account data, so its nav entry only shows when logged in
  const [loggedIn, setLoggedIn] = useState(false)
  // single source of account state: AccountEntry reports every change (initial
  // load, login, logout), keeping the greeting name and the nav entry in sync
  const handleAccountStatus = useCallback((s: AccountStatus | null) => {
    const on = s?.loggedIn ?? false
    setLoggedIn(on)
    if (!on) setCloudMode(false)
    const name = on ? (s?.email ?? '').split('@')[0] : ''
    setAccountName(name ? name[0].toUpperCase() + name.slice(1) : '')
  }, [])
  const [greetAskKey] = useState(
    () => GREET_ASK_KEYS[Math.floor(Math.random() * GREET_ASK_KEYS.length)]!,
  )

  // ── Folder tree state ──
  // the default save folder first, then the folders the user added; `root` is the default one
  const [roots, setRoots] = useState<FolderRoot[]>([])
  const [workspaceReferences, setWorkspaceReferences] = useState<
    import('../../shared/workspace-agent-api').WorkspaceFileEntry[]
  >([])
  const [workspaceDropError, setWorkspaceDropError] = useState('')
  const root = roots[0] ?? null
  const canMove = roots.some((r) => r.usable)
  const editableAt = (path: string) => rootOf(path, roots)?.usable !== false
  const [panelDrop, setPanelDrop] = useState(false)
  const [treeState] = useState(readTreeState)
  const folderSection=navigationKey('home-folders')
  const showFolderTree=useNavigationOpen(folderSection)
  const [selectedFolder, setSelectedFolder] = useState<string | null>(null)
  const [expanded, setExpanded] = useState<ReadonlySet<string>>(() => new Set(treeState.expanded))
  // a root without a saved layout of its own is opened once when first seen
  const seededRoot = useRef<string | null>(null)
  const {
    listings,
    load: loadFolder,
    invalidate: invalidateFolders,
    reset: resetFolders,
    tracked: trackedFolder,
  } = useFolderListings()
  // open folder menu: path + fixed-position anchor (viewport coords), so the
  // popup can escape the scrollable tree without the tree losing overflow-y
  const [folderMenu, setFolderMenu] = useState<{
    path: string
    where: 'tree' | 'table'
    x: number
    y: number
    above: number
    align: 'start' | 'end'
  } | null>(null)
  const menuOpenAt = (where: 'tree' | 'table', path: string) =>
    folderMenu?.where === where && folderMenu.path === path
  const folderMenuWrapRef = useRef<HTMLDivElement>(null)
  const folderMenuPopRef = useRef<HTMLDivElement>(null)
  const [folderRenaming, setFolderRenaming] = useState<{
    path: string
    where: 'tree' | 'table'
    value: string
  } | null>(null)
  // inline "new folder" input in the tree, under this parent
  const [creating, setCreating] = useState<{ parent: string } | null>(null)
  const [newFolderName, setNewFolderName] = useState('')
  const [confirmDeleteFolder, setConfirmDeleteFolder] = useState<string | null>(null)
  // move-to-folder picker for these paths; then the conflict prompt for the ones that collided
  const [movePicker, setMovePicker] = useState<string[] | null>(null)
  const [conflict, setConflict] = useState<{ paths: string[]; targetDir: string } | null>(null)
  // folder row currently hovered by a drag (sidebar or table)
  const [dropTarget, setDropTarget] = useState<string | null>(null)
  const dragExpandTimer = useRef<number | null>(null)

  const loadRoot = useCallback(() => {
    void window.aiOffice
      .registeredWorkspaceFiles?.()
      .then(setWorkspaceReferences)
      .catch(() => {})
    void window.aiOffice.folderRoots().then((next) => {
      setRoots((prev) => {
        if (prev[0] && prev[0].path !== next[0]?.path) {
          // the default save folder changed in settings: the old tree is meaningless
          resetFolders()
          setSelectedFolder(null)
          setExpanded(new Set(next.map((r) => r.path)))
        } else if (prev.length > 0) {
          // a folder just added opens so its contents show right away
          const known = new Set(prev.map((r) => r.path))
          const added = next.filter((r) => !known.has(r.path)).map((r) => r.path)
          if (added.length > 0) setExpanded((e) => new Set([...e, ...added]))
        }
        return next
      })
    })
  }, [resetFolders])

  useEffect(loadRoot, [loadRoot])

  useEffect(() => {
    if (root?.usable) writeTreeState({ expanded: [...expanded], root: root.path })
  }, [expanded, root])

  useEffect(() => {
    if (!root?.usable) return
    if (seededRoot.current !== root.path) {
      seededRoot.current = root.path
      if (treeState.root !== root.path) {
        // a layout saved for another root is not ours: start from the root rows
        setExpanded(new Set(roots.map((r) => r.path)))
        return
      }
    }
    for (const dir of expanded) loadFolder(dir)
  }, [root, roots, expanded, loadFolder, treeState])

  useEffect(() => {
    if (selectedFolder) loadFolder(selectedFolder)
  }, [selectedFolder, loadFolder])

  // a remembered selection that no longer exists (deleted in Finder) falls back to the root
  useEffect(() => {
    if (!selectedFolder || roots.length === 0) return
    const owner = rootOf(selectedFolder, roots)
    if (!owner?.readable) {
      setSelectedFolder(null)
      return
    }
    if (listings.get(selectedFolder)?.missing) {
      setSelectedFolder(selectedFolder === owner.path ? null : dirOf(selectedFolder))
    }
  }, [roots, selectedFolder, listings])

  useEffect(() => {
    return window.aiOffice.onFolderChanged((dirs) => {
      invalidateFolders(dirs.filter(trackedFolder))
      loadRoot()
    })
  }, [invalidateFolders, trackedFolder, loadRoot])

  // ── Paged loading ──
  // stale responses are dropped via a request sequence number (when views/filters switch quickly)
  const requestSeq = useRef(0)
  const entriesLen = useRef(0)
  entriesLen.current = entries.length

  /** reload the list; keepCount keeps the loaded row count (refresh), otherwise back to page one */
  const reload = (keepCount: boolean) => {
    const seq = ++requestSeq.current
    const ext = filter === 'all' ? undefined : filter
    // the group pills only scope the Starred view's own list; the sidebar
    // counters and the other view stay group-agnostic
    const group = view === 'starred' && groupFilter ? groupFilter : undefined
    const limit = keepCount ? Math.max(entriesLen.current, PAGE_SIZE) : PAGE_SIZE
    const primary = view === 'recent' ? window.aiOffice.recents : window.aiOffice.starred
    const secondary = view === 'recent' ? window.aiOffice.starred : window.aiOffice.recents
    void primary({ offset: 0, limit, ext, group }).then((page) => {
      if (seq !== requestSeq.current) return
      setEntries(page.entries)
      setListTotal(page.total)
      setNavCounts((prev) =>
        view === 'recent'
          ? { ...prev, recent: visiblePageCount(page) }
          : { ...prev, starred: visiblePageCount(page) },
      )
    })
    // The other view fetches only its count under the same active filter.
    void secondary({ offset: 0, limit: 0, ext }).then((page) => {
      if (seq !== requestSeq.current) return
      setNavCounts((prev) =>
        view === 'recent'
          ? { ...prev, starred: visiblePageCount(page) }
          : { ...prev, recent: visiblePageCount(page) },
      )
    })
    // the group pills live on the renderer, so their list rides along with
    // every reload; a vanished group (last file unstarred/ungrouped) clears
    // the filter instead of showing a silently empty list
    void window.aiOffice.starredGroups().then((groups) => {
      if (seq !== requestSeq.current) return
      setStarredGroups(groups)
      setGroupFilter((cur) => (cur && !groups.includes(cur) ? null : cur))
    })
  }
  const reloadRef = useRef(reload)
  reloadRef.current = reload

  /** everything on screen re-pulls: the paged list, the root and every loaded folder */
  const refresh = () => {
    reloadRef.current(true)
    loadRoot()
    invalidateFolders([...listings.keys()])
  }
  const refreshRef = useRef(refresh)
  refreshRef.current = refresh

  useEffect(() => {
    reloadRef.current(false)
  }, [view, filter, groupFilter])

  const q = searchQuery.trim()
  useEffect(() => {
    if (!q) {
      searchSeq.current++
      setSearchPage(null)
      return
    }
    let timer = 0
    const run = () => {
      if (composingRef.current) {
        timer = window.setTimeout(run, 150)
        return
      }
      const seq = ++searchSeq.current
      const ext = filter === 'all' ? undefined : filter
      void window.aiOffice.searchFiles({ q, ext, limit: 100 }).then((page) => {
        if (seq !== searchSeq.current) return
        setSearchPage(page)
        // results grow while the background index catches up
        if (page.index.pending > 0 || page.index.scanning) timer = window.setTimeout(run, 1500)
      })
    }
    timer = window.setTimeout(run, 150)
    return () => window.clearTimeout(timer)
  }, [q, filter])

  // Jev judges the top local hits once they settle; the main process answers null when reranking is off.
  // The key changes only with the query, filter or candidate set, so index polls do not restart the timer.
  const rerankKey =
    q && searchPage && searchPage.hits.length >= 2
      ? [q, filter, ...searchPage.hits.slice(0, 20).map((h) => h.path)].join('\n')
      : ''
  useEffect(() => {
    if (!rerankKey) return
    const key = rerankKey
    const paths = key.split('\n').slice(2)
    const timer = window.setTimeout(() => {
      void window.aiOffice.rerankSearch({ q, paths }).then((result) => {
        if (result) setRerank({ key, result })
        else setRerank((cur) => (cur && cur.key === key ? null : cur))
      })
    }, 600)
    return () => window.clearTimeout(timer)
  }, [q, filter, rerankKey, rerankSettingsTick])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.altKey || event.shiftKey) return
      if (event.key !== 'f' && event.key !== 'p') return
      const input = searchInputRef.current
      if (!input) return
      event.preventDefault()
      input.focus()
      input.select()
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [])

  useEffect(() => {
    const onFocus = () => refreshRef.current()
    window.addEventListener('focus', onFocus)
    return () => window.removeEventListener('focus', onFocus)
  }, [])

  // a rename from the tab strip happens while this renderer already has focus
  useEffect(() => onFilesChanged(() => refreshRef.current()), [])

  const hasMore = entries.length < listTotal

  // unified dismissal: outside press, window blur, chrome press (tab strip / window drag)
  useDismissablePopover(fileSortMenuOpen, () => setFileSortMenuOpen(false), {
    inside: () => [fileSortRef.current],
  })

  const loadMore = () => {
    if (loadingMore || !hasMore) return
    setLoadingMore(true)
    const seq = requestSeq.current
    const ext = filter === 'all' ? undefined : filter
    const api = view === 'recent' ? window.aiOffice.recents : window.aiOffice.starred
    void api({ offset: entriesLen.current, limit: PAGE_SIZE, ext }).then((page) => {
      setLoadingMore(false)
      if (seq !== requestSeq.current) return
      setEntries((prev) => [...prev, ...page.entries])
      setListTotal(page.total)
    })
  }
  const loadMoreRef = useRef(loadMore)
  loadMoreRef.current = loadMore

  // oldest-first over a partially loaded list would miss the tail pages —
  // keep pulling until the list is complete (backend caps recents at 100)
  useEffect(() => {
    if (fileSort === 'oldest' && hasMore) loadMoreRef.current()
  }, [fileSort, hasMore, entries.length])

  // Load the next page once the bottom sentinel enters the viewport (240px early);
  // depending on entries.length rebuilds the observer after each page — observe fires an immediate
  // callback, so while the sentinel stays in view we keep loading until full or exhausted
  const sentinelRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    const el = sentinelRef.current
    if (!el) return
    const observer = new IntersectionObserver(
      (records) => {
        if (records.some((r) => r.isIntersecting)) loadMoreRef.current()
      },
      { rootMargin: '240px' },
    )
    observer.observe(el)
    return () => observer.disconnect()
  }, [hasMore, entries.length])

  // unified dismissal: outside press, window blur, chrome press (tab strip / window drag)
  useDismissablePopover(rowMenu !== null, () => setRowMenu(null), {
    inside: () => [rowMenuWrapRef.current],
  })
  useDismissablePopover(folderMenu !== null, () => setFolderMenu(null), {
    inside: () => [folderMenuWrapRef.current],
  })
  // the fixed-position folder menu would detach from its row while the tree scrolls
  useEffect(() => {
    if (!folderMenu) return
    const close = () => setFolderMenu(null)
    window.addEventListener('scroll', close, true)
    return () => window.removeEventListener('scroll', close, true)
  }, [folderMenu])
  // open to the right of the anchor, flipped above when short of room below, clamped to the viewport
  useLayoutEffect(() => {
    const el = folderMenuPopRef.current
    if (!folderMenu || !el) return
    const { left, top } = placeFolderMenu(
      folderMenu,
      { width: el.offsetWidth, height: el.offsetHeight },
      { width: fixedViewportWidth(), height: document.documentElement.clientHeight },
    )
    el.style.left = `${left}px`
    el.style.top = `${top}px`
  }, [folderMenu])

  // Escape closes the row menu and the confirm dialogs
  useEscapeToClose(
    rowMenu !== null ||
      folderMenu !== null ||
      confirmDelete !== null ||
      confirmMissing !== null ||
      confirmDeleteFolder !== null,
    () => {
      setRowMenu(null)
      setFolderMenu(null)
      setConfirmDelete(null)
      setConfirmMissing(null)
      setConfirmDeleteFolder(null)
    },
  )

  // WPS-style sortable "modified" column header, shared by both file tables
  const renderModifiedHeader = () => (
    <div className="cloud-col-sort" ref={fileSortRef}>
      <button
        className="cloud-col-sort-btn"
        aria-haspopup="menu"
        aria-expanded={fileSortMenuOpen}
        onClick={() => setFileSortMenuOpen((o) => !o)}
      >
        {t('colModified')}
        <svg
          width="12"
          height="12"
          viewBox="0 0 16 16"
          fill="none"
          aria-hidden="true"
          style={fileSort === 'oldest' ? { transform: 'rotate(180deg)' } : undefined}
        >
          <path
            d="M8 3v10M4.5 9.5L8 13l3.5-3.5"
            stroke="currentColor"
            strokeWidth="1.4"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      </button>
      {fileSortMenuOpen && (
        <div className="cloud-sort-menu" role="menu">
          {(['recent', 'oldest'] as const).map((key) => (
            <button
              key={key}
              className={fileSort === key ? 'active' : ''}
              role="menuitemradio"
              aria-checked={fileSort === key}
              onClick={() => {
                setFileSort(key)
                setFileSortMenuOpen(false)
              }}
            >
              <SortCheck visible={fileSort === key} />
              {t(key === 'recent' ? 'cloudSortRecent' : 'cloudSortOldest')}
            </button>
          ))}
        </div>
      )}
    </div>
  )

  // ── Plain view (no folder selected): filtering runs in the main process; entries is the visible list ──
  const selectedPaths = entries.filter((e) => selected.has(e.path)).map((e) => e.path)
  const allSelected = entries.length > 0 && selectedPaths.length === entries.length

  // folder view: files of the selected folder under the type filter; shares the same `selected` set
  const folderListing = selectedFolder ? listings.get(selectedFolder) : undefined
  const folderFiles = (folderListing?.files ?? []).filter((e) => matchesFilter(e, filter))
  const folderSubfolders = folderListing?.folders ?? []
  const folderSelectedPaths = folderFiles.filter((e) => selected.has(e.path)).map((e) => e.path)
  const folderAllSelected =
    folderFiles.length > 0 && folderSelectedPaths.length === folderFiles.length

  const changeView = (next: 'recent' | 'starred') => {
    setBotMode(false)
    setView(next)
    setSelectedFolder(null)
    setCloudMode(false)
    setAskMode(false)
    setSelected(new Set())
    setRowMenu(null)
    setGroupFilter(null)
  }

  const changeFilter = (key: string) => {
    setFilter(key)
    setSelected(new Set())
    setRowMenu(null)
  }

  const changeGroupFilter = (group: string | null) => {
    setGroupFilter(group)
    setSelected(new Set())
    setRowMenu(null)
  }

  const selectFolder = (dir: string) => {
    setSelectedFolder(dir)
    setBotMode(false)
    setCloudMode(false)
    setAskMode(false)
    setSelected(new Set())
    setRowMenu(null)
    setFolderMenu(null)
  }

  const toggleExpanded = (dir: string) => {
    setExpanded((prev) => {
      const next = new Set(prev)
      if (next.has(dir)) next.delete(dir)
      else next.add(dir)
      return next
    })
  }

  const expandTo = (dir: string) => {
    const owner = rootOf(dir, roots)
    if (!owner) return
    setExpanded((prev) => {
      const next = new Set(prev)
      for (const crumb of crumbsOf(owner, dir)) next.add(crumb.path)
      return next
    })
  }

  const toggleSelect = (path: string, on: boolean) => {
    setSelected((prev) => {
      const next = new Set(prev)
      if (on) next.add(path)
      else next.delete(path)
      return next
    })
  }

  const toggleSelectAll = () => {
    setSelected(allSelected ? new Set() : new Set(entries.map((e) => e.path)))
  }

  const toggleSelectAllFolder = () => {
    setSelected(folderAllSelected ? new Set() : new Set(folderFiles.map((e) => e.path)))
  }

  const toggleStar = (path: string) => {
    void window.aiOffice.toggleStar(path).then(refresh)
  }

  /** star the documents in a folder, so Ask AI can answer from all of them (#3167) */
  const starFolderFiles = (path: string) => {
    setFolderMenu(null)
    void window.aiOffice.starFolderFiles?.(path).then(refresh)
  }

  const removeRecent = (paths: string[]) => {
    setRowMenu(null)
    setSelected(new Set())
    void window.aiOffice.removeRecent(paths).then(refresh)
  }

  /** the Starred view's bulk action: drop the stars, keep the recents entries */
  const unstarSelected = (paths: string[]) => {
    setRowMenu(null)
    setSelected(new Set())
    void window.aiOffice.unstarPaths(paths).then(refresh)
  }

  /** put rows into a group (null = out of their group); the pills list and
   *  the filtered list come back with the refresh */
  const assignGroup = (paths: string[], group: string | null) => {
    setGroupPicker(null)
    setRowMenu(null)
    void window.aiOffice.setStarredGroup(paths, group).then(refresh)
  }

  const deleteFiles = (paths: string[]) => {
    setRowMenu(null)
    setConfirmDelete(paths)
  }

  const confirmDeleteNow = () => {
    const paths = confirmDelete ?? []
    setConfirmDelete(null)
    setSelected(new Set())
    void window.aiOffice.deleteFiles(paths).then(refresh)
  }

  const duplicateFile = (path: string) => {
    setRowMenu(null)
    void window.aiOffice.duplicateFile(path).then(refresh)
  }

  const startRename = (entry: RecentEntry) => {
    setRowMenu(null)
    setRenaming({ path: entry.path, value: baseName(entry) })
  }

  const commitRename = (entry: RecentEntry) => {
    const value = renaming?.value.trim() ?? ''
    setRenaming(null)
    if (!value || value === baseName(entry)) return
    const newName = entry.ext ? `${value}.${entry.ext}` : value
    void window.aiOffice.renameFile(entry.path, newName).then((result) => {
      if (!result.ok) window.alert(result.error ?? t('renameFailed'))
      refresh()
    })
  }

  // ── Folder actions ──

  const startCreateFolder = (parent: string) => {
    setNavigationOpen([folderSection],true)
    setFolderMenu(null)
    expandTo(parent)
    setCreating({ parent })
    setNewFolderName('')
  }

  // inline inputs commit on Enter or blur and cancel on Escape; the blur an
  // unmount may fire reads the edit from refs mirrored during render, so a
  // finished or cancelled edit is a no-op (see FolderPicker.commitCreate)
  const creatingFolderRef = useRef<{ parent: string; name: string } | null>(null)
  creatingFolderRef.current = creating ? { parent: creating.parent, name: newFolderName } : null
  const folderRenamingRef = useRef(folderRenaming)
  folderRenamingRef.current = folderRenaming

  const commitCreateFolder = async () => {
    const pending = creatingFolderRef.current
    creatingFolderRef.current = null
    const name = pending?.name.trim()
    setCreating(null)
    setNewFolderName('')
    if (!pending || !name) return
    const result = await window.aiOffice.createFolder(pending.parent, name)
    if (!result.ok) {
      window.alert(result.error ?? t('renameFailed'))
      return
    }
    invalidateFolders([pending.parent])
  }

  const startRenameFolder = (entry: { path: string; name: string }, where: 'tree' | 'table') => {
    setFolderMenu(null)
    setRowMenu(null)
    setFolderRenaming({ path: entry.path, where, value: entry.name })
  }

  const commitRenameFolder = async () => {
    const pending = folderRenamingRef.current
    folderRenamingRef.current = null
    setFolderRenaming(null)
    if (!pending) return
    const value = pending.value.trim()
    if (!value || value === fileName(pending.path)) return
    const result = await window.aiOffice.renameFolder(pending.path, value)
    if (!result.ok) {
      window.alert(result.error ?? t('renameFailed'))
      return
    }
    if (result.path) {
      const renamed = result.path
      // selection / expansion follow the renamed folder (and anything inside it)
      const rebase = (p: string) =>
        p === pending.path || isUnder(pending.path, p) ? renamed + p.slice(pending.path.length) : p
      setExpanded((prev) => new Set([...prev].map(rebase)))
      if (selectedFolder) setSelectedFolder(rebase(selectedFolder))
    }
    refresh()
  }

  const confirmDeleteFolderNow = async () => {
    const dir = confirmDeleteFolder
    setConfirmDeleteFolder(null)
    if (!dir) return
    await window.aiOffice.deleteFolder(dir)
    if (selectedFolder && (selectedFolder === dir || isUnder(dir, selectedFolder))) {
      setSelectedFolder(dirOf(dir))
    }
    refresh()
  }

  const startMove = (paths: string[]) => {
    setRowMenu(null)
    setFolderMenu(null)
    if (paths.length > 0) setMovePicker(paths)
  }

  const doMove = async (paths: string[], targetDir: string, policy: MoveConflictPolicy) => {
    setMovePicker(null)
    setConflict(null)
    setSelected(new Set())
    const result = await window.aiOffice.movePaths(paths, targetDir, policy)
    if (result.moved.length > 0 && selectedFolder) {
      // a moved folder that held the selection drags the selection along
      for (const { from, to } of result.moved) {
        if (selectedFolder === from || isUnder(from, selectedFolder)) {
          setSelectedFolder(to + selectedFolder.slice(from.length))
        }
      }
    }
    refresh()
    if (result.failed.length > 0) window.alert(result.failed[0].error)
    if (result.conflicts.length > 0) setConflict({ paths: result.conflicts, targetDir })
  }

  // ── Drag & drop (rows → folder rows) ──

  const dragPathsFor = (path: string, context: 'global' | 'folder'): string[] => {
    const pool = context === 'folder' ? folderSelectedPaths : selectedPaths
    return pool.includes(path) ? pool : [path]
  }

  const onRowDragStart = (event: ReactDragEvent, paths: string[], root = false) => {
    beginPathDrag(event, paths, root)
    setRowMenu(null)
  }

  const chatDropProps = (withPrompt = false) => ({
    onDragEnter: (e: ReactDragEvent) => {
      if (canDropInChat(e.dataTransfer)) {
        e.preventDefault()
        e.stopPropagation()
      }
    },
    onDragOver: (e: ReactDragEvent) => {
      if (!canDropInChat(e.dataTransfer)) return
      e.preventDefault()
      e.stopPropagation()
      e.dataTransfer.dropEffect = 'copy'
      e.currentTarget.setAttribute('data-chat-over', 'true')
    },
    onDragLeave: (e: ReactDragEvent) => {
      if (!e.currentTarget.contains(e.relatedTarget as Node | null))
        e.currentTarget.removeAttribute('data-chat-over')
    },
    onDrop: (e: ReactDragEvent) => {
      if (!canDropInChat(e.dataTransfer)) return
      e.preventDefault()
      e.stopPropagation()
      e.currentTarget.removeAttribute('data-chat-over')
      void createChatFromHome(droppedPaths(e.dataTransfer), withPrompt ? homePrompt : undefined)
    },
  })
  const openingFolderChat = useRef(false)
  const createChatFromHome = async (paths: string[], prompt?: string) => {
    if (openingFolderChat.current || !paths.length) return
    openingFolderChat.current = true
    setFolderMenu(null)
    setWorkspaceDropError('')
    try {
      const api = window.aiOfficeWorkspaceAgent!
      let session = await api.folderConversation(paths)
      if (!session) {
        const ws = await api.getWorkspace()
        if (!ws) return
        session = await api.createSession(ws.id)
        await api.attachContextFiles(session.id, paths)
      }
      setNavigationOpen([folderSection], true)
      await api.openHome(session.id)
      if (prompt?.trim()) {
        setGuideDraft({ text: prompt, sessionId: session.id })
        setHomePrompt((previous) => (previous === prompt ? '' : previous))
      }
    } catch (cause) {
      setWorkspaceDropError(String(cause))
    } finally {
      openingFolderChat.current = false
    }
  }

  const clearDragExpand = () => {
    if (dragExpandTimer.current !== null) {
      window.clearTimeout(dragExpandTimer.current)
      dragExpandTimer.current = null
    }
  }

  const folderDropProps = (dir: string, { autoExpand }: { autoExpand: boolean }) => ({
    onDragOver: (event: ReactDragEvent) => {
      if (rootOf(dir, roots)?.usable === false) return
      if (!canMoveDrag(event.dataTransfer)) return
      event.preventDefault()
      event.dataTransfer.dropEffect = 'move'
      if (dropTarget !== dir) {
        setDropTarget(dir)
        clearDragExpand()
        if (autoExpand && !expanded.has(dir)) {
          dragExpandTimer.current = window.setTimeout(() => {
            setExpanded((prev) => new Set([...prev, dir]))
          }, DRAG_EXPAND_DELAY_MS)
        }
      }
    },
    onDragLeave: (event: ReactDragEvent) => {
      if (event.currentTarget.contains(event.relatedTarget as Node | null)) return
      if (dropTarget === dir) setDropTarget(null)
      clearDragExpand()
    },
    onDrop: (event: ReactDragEvent) => {
      event.preventDefault()
      setDropTarget(null)
      clearDragExpand()
      if (!canMoveDrag(event.dataTransfer))return
      const paths = internalPaths(event.dataTransfer).filter((p) => p !== dir && !isUnder(p, dir))
      if (paths.length > 0) void doMove(paths, dir, 'ask')
    },
  })

  // ── New file (lands in the selected folder) ──
  const newFileOpts =
    selectedFolder && root && selectedFolder !== root.path && rootOf(selectedFolder, roots)?.usable
      ? { dir: selectedFolder }
      : undefined

  const NEW_ITEMS = [
    {
      ext: 'docx',
      title: t('newDoc'),
      sub: '.docx',
      action: () => window.aiOffice.newDoc(newFileOpts),
    },
    {
      ext: 'xlsx',
      title: t('newSheet'),
      sub: '.xlsx',
      action: () => window.aiOffice.newSheet(newFileOpts),
    },
    {
      ext: 'pptx',
      title: t('newSlide'),
      sub: '.pptx',
      action: () => window.aiOffice.newSlide(newFileOpts),
    },
    {
      ext: 'md',
      title: t('newMarkdown'),
      sub: '.md',
      action: () => window.aiOffice.newMarkdown(newFileOpts),
    },
    {
      ext: 'html',
      title: t('newHtml'),
      sub: '.html',
      action: () => window.aiOffice.newHtml(newFileOpts),
    },
    {
      ext: 'pdf',
      title: t('newPdf'),
      sub: '.pdf',
      action: () => window.aiOffice.newPdf(newFileOpts),
    },
  ]

  const formatNames:Record<string,string>={docx:'文档',xlsx:'表格',pptx:'演示文稿',md:'Markdown',html:'HTML',pdf:'PDF'}

  function renderQuickCards() {
    const zh = lang.startsWith('zh')
    return (
      <div className="quick-create" aria-label={t('secQuickStart')}>
        <div className="quick-create-head">
          <span className="quick-create-label">{zh ? '快速新建' : 'Create new'}</span>
          <button
            type="button"
            className="quick-open-link"
            data-tip={OPEN_LOCAL_EXTENSIONS}
            onClick={() => void window.aiOffice.browse()}
          >
            <OpenFileIcon aria-hidden="true" />
            <span>{t('openLocal')}</span>
          </button>
        </div>
        <div className="quick-cards">
          {NEW_ITEMS.map((item) => (
            <button
              type="button"
              key={item.ext}
              className="quick-card"
              data-format={item.ext}
              title={`${item.title} (${item.sub})`}
              onClick={() => void item.action()}
            >
              <DocumentGlyph ext={item.ext} />
              <span className="quick-card-text">
                <span className="quick-title">{zh ? formatNames[item.ext] : item.title}</span>
                <span className="quick-sub">{item.sub}</span>
              </span>
            </button>
          ))}
        </div>
      </div>
    )
  }

  // ── Sidebar folder tree ──

  const addFolderRoot = () => {
    void window.aiOffice.addFolderRoot().then((added) => {
      if (added) {
        setNavigationOpen([folderSection], true)
        loadRoot()
      }
    })
  }

  /** the folder leaves the list only; whatever it held on disk stays where it is */
  const removeFolderRoot = (path: string) => {
    setFolderMenu(null)
    if (selectedFolder && isUnder(path, selectedFolder)) setSelectedFolder(null)
    setExpanded((prev) => new Set([...prev].filter((dir) => !isUnder(path, dir))))
    void window.aiOffice.removeFolderRoot(path).then(loadRoot)
  }

  // Dropped paths join the global catalog in place; selecting one remains an explicit action.
  const panelDropProps = {
    onDragOver: (event: ReactDragEvent) => {
      if (!event.dataTransfer.types.includes('Files')) return
      event.preventDefault()
      const allowed = event.dataTransfer.effectAllowed
      event.dataTransfer.dropEffect = /^(all|uninitialized|link|copyLink|linkMove)$/.test(allowed)
        ? 'link'
        : /^(copy|copyMove)$/.test(allowed) ? 'copy' : 'none'
      if (!panelDrop) setPanelDrop(true)
    },
    onDragLeave: (event: ReactDragEvent) => {
      if (event.currentTarget.contains(event.relatedTarget as Node | null)) return
      setPanelDrop(false)
    },
    onDrop: (event: ReactDragEvent) => {
      if (!event.dataTransfer.types.includes('Files')) return
      event.preventDefault()
      event.stopPropagation()
      setPanelDrop(false)
      const paths = Array.from(event.dataTransfer.files)
        .map((file) => window.aiOffice.pathForFile(file))
        .filter(Boolean)
      if (paths.length === 0) return
      setWorkspaceDropError('')
      void window.aiOffice
        .dropFolderRoots(paths)
        .then(() => {
          setNavigationOpen([folderSection], true)
          return loadRoot()
        })
        .catch((cause) => setWorkspaceDropError(String(cause)))
    },
  }

  const renderFolderMenu = (entry: { path: string; name: string }, rootEntry?: FolderRoot) => (
    <div
      className="folder-menu-wrap"
      ref={menuOpenAt('tree', entry.path) ? folderMenuWrapRef : undefined}
    >
      <button
        className="folder-more-btn"
        aria-label={t('folderMoreActions', { name: entry.name })}
        aria-expanded={menuOpenAt('tree', entry.path)}
        onClick={(e) => {
          e.stopPropagation()
          if (menuOpenAt('tree', entry.path)) {
            setFolderMenu(null)
            return
          }
          const rect = e.currentTarget.getBoundingClientRect()
          setFolderMenu({
            path: entry.path,
            where: 'tree',
            x: rect.right,
            y: rect.bottom + 4,
            above: rect.top - 4,
            align: 'end',
          })
        }}
      >
        <MoreDots />
      </button>
      {folderMenu && menuOpenAt('tree', entry.path) && (
        <div className="folder-menu" role="menu" ref={folderMenuPopRef}>
          {(rootEntry?.readable??true)&&<button role="menuitem" onClick={()=>void createChatFromHome([entry.path])}>{zhUi?'在 AI 大狗中新建会话':'Start AI chat here'}</button>}
          {editableAt(entry.path) && (
            <button role="menuitem" onClick={() => startCreateFolder(entry.path)}>
              {t('newSubfolder')}
            </button>
          )}
          {!rootEntry && editableAt(entry.path) && (
            <button role="menuitem" onClick={() => startRenameFolder(entry, 'tree')}>
              {t('rename')}
            </button>
          )}
          {!rootEntry && editableAt(entry.path) && (
            <button role="menuitem" onClick={() => startMove([entry.path])}>
              {t('moveToFolder')}
            </button>
          )}
          {(rootEntry?.readable ?? true) && (
            <button
              role="menuitem"
              onClick={() => {
                setFolderMenu(null)
                void window.aiOffice.revealPath(entry.path)
              }}
            >
              {t('revealInFolder')}
            </button>
          )}
          {(rootEntry?.readable ?? true) && (
            <button role="menuitem" onClick={() => starFolderFiles(entry.path)}>
              {t('starFolderFiles')}
            </button>
          )}
          {!rootEntry && editableAt(entry.path) && (
            <>
              <div className="row-menu-divider" />
              <button
                role="menuitem"
                className="danger"
                onClick={() => {
                  setFolderMenu(null)
                  setConfirmDeleteFolder(entry.path)
                }}
              >
                {t('deleteFolder')}
              </button>
            </>
          )}
          {rootEntry?.removable && (
            <>
              <div className="row-menu-divider" />
              <button role="menuitem" onClick={() => removeFolderRoot(entry.path)}>
                {t('removeFolderRoot')}
              </button>
            </>
          )}
        </div>
      )}
    </div>
  )

  const renderNewFolderInput = (depth: number) => (
    <li className="tree-item">
      <div className="tree-row" style={{ paddingLeft: 8 + depth * 14 }}>
        <span className="tree-chevron" aria-hidden="true" />
        <span className="tree-icon" aria-hidden="true">
          <FolderIcon />
        </span>
        <input
          className="folder-rename-input inline"
          autoFocus
          placeholder={t('untitledFolder')}
          value={newFolderName}
          onChange={(e) => setNewFolderName(e.target.value)}
          onBlur={() => void commitCreateFolder()}
          onKeyDown={(e) => {
            e.stopPropagation()
            if (e.nativeEvent.isComposing) return
            if (e.key === 'Enter') void commitCreateFolder()
            if (e.key === 'Escape') {
              setCreating(null)
              setNewFolderName('')
            }
          }}
        />
      </div>
    </li>
  )

  function renderTreeNode(
    entry: { path: string; name: string; hasSubfolders: boolean },
    depth: number,
  ): ReactElement {
    const rootEntry = roots.find((r) => r.path === entry.path)
    const isRoot = rootEntry !== undefined
    const unavailable = rootEntry !== undefined && !rootEntry.readable
    const isOpen = expanded.has(entry.path) && !unavailable
    const children = listings.get(entry.path)?.folders ?? []
    const isActive = selectedFolder === entry.path
    const isRenaming = folderRenaming?.where === 'tree' && folderRenaming.path === entry.path
    const showChevron = !unavailable && (isRoot || entry.hasSubfolders || children.length > 0)
    return (
      <li key={entry.path} className="tree-item">
        <div
          className={`tree-row${isActive ? ' active' : ''}${dropTarget === entry.path ? ' drop-target' : ''}${unavailable ? ' unavailable' : ''}`}
          style={{ paddingLeft: 8 + depth * 14 }}
          role="treeitem"
          aria-selected={isActive}
          aria-expanded={showChevron ? isOpen : undefined}
          tabIndex={0}
          title={isRoot ? entry.path : undefined}
          onClick={() => {
            if (!unavailable) selectFolder(entry.path)
          }}
          onKeyDown={(e) => {
            if (e.target !== e.currentTarget) return
            if (e.key === 'Enter' && !unavailable) selectFolder(entry.path)
            if (showChevron && (e.key==='ArrowRight'||e.key==='ArrowLeft')) {
              e.preventDefault()
              if ((e.key==='ArrowRight')!==isOpen) toggleExpanded(entry.path)
            }
          }}
          onContextMenu={(e) => {
            e.preventDefault()
            setFolderMenu({
              path: entry.path,
              where: 'tree',
              x: e.clientX + 2,
              y: e.clientY + 2,
              above: e.clientY + 2,
              align: 'start',
            })
          }}
          draggable={!unavailable && !isRenaming}
          onDragStart={(e) => onRowDragStart(e, [entry.path],isRoot)}
          {...folderDropProps(entry.path, { autoExpand: true })}
        >
          <button
            className="tree-chevron"
            tabIndex={-1}
            type="button"
            aria-label={`${isOpen ? (lang.startsWith('zh') ? '收起' : 'Collapse') : (lang.startsWith('zh') ? '展开' : 'Expand')} ${entry.name}`}
            aria-expanded={showChevron ? isOpen : undefined}
            style={{ visibility: showChevron ? undefined : 'hidden' }}
            onClick={(e) => {
              e.stopPropagation()
              toggleExpanded(entry.path)
            }}
          >
            <Chevron open={isOpen} />
          </button>
          <span className="tree-icon" aria-hidden="true">
            <FolderIcon open={isOpen} />
          </span>
          {isRenaming ? (
            <input
              className="folder-rename-input inline"
              value={folderRenaming.value}
              autoFocus
              onFocus={(e) => e.target.select()}
              onClick={(e) => e.stopPropagation()}
              onChange={(e) =>
                setFolderRenaming({ path: entry.path, where: 'tree', value: e.target.value })
              }
              onBlur={() => void commitRenameFolder()}
              onKeyDown={(e) => {
                e.stopPropagation()
                if (e.nativeEvent.isComposing) return
                if (e.key === 'Enter') void commitRenameFolder()
                if (e.key === 'Escape') setFolderRenaming(null)
              }}
            />
          ) : (
            <span className="tree-name">{entry.name}</span>
          )}
          {unavailable && <span className="tree-hint">{t('rootUnavailable')}</span>}
          {renderFolderMenu(entry, rootEntry)}
        </div>
        {isOpen && (children.length > 0 || creating?.parent === entry.path) && (
          <ul className="tree-children" role="group">
            {creating?.parent === entry.path && renderNewFolderInput(depth + 1)}
            {children.map((child) => renderTreeNode(child, depth + 1))}
          </ul>
        )}
      </li>
    )
  }

  function renderFolderPanel() {
    const createIn = selectedFolder ?? root?.path
    const canCreate = createIn !== undefined && rootOf(createIn, roots)?.usable === true
    return (
      <div className={`folder-panel${panelDrop ? ' drop-target' : ''}`} {...panelDropProps}>
        <div className="folder-panel-head">
          <button
            type="button"
            className="folder-panel-title home-folder-disclosure"
            aria-expanded={showFolderTree}
            aria-controls="home-folder-tree"
            onClick={() => {
              setFolderMenu(null)
              setNavigationOpen([folderSection], !showFolderTree)
            }}
          >
            <Chevron open={showFolderTree} />
            {t('folders')}
          </button>
          <div className="folder-panel-actions">
            {roots.length > 0 && (
              <button
                className="folder-add-btn folder-add-root-btn"
                data-tip={t('addFolderRoot')}
                aria-label={t('addFolderRoot')}
                onClick={addFolderRoot}
              >
                <svg
                  width="14"
                  height="14"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2.4"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  aria-hidden="true"
                >
                  <path d="M2 9V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H20a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2v-1" />
                  <path d="M2 13h10" />
                  <path d="m9 16 3-3-3-3" />
                </svg>
              </button>
            )}
            {canCreate && (
              <button
                className="folder-add-btn folder-new-btn"
                data-tip={t('newFolder')}
                aria-label={t('newFolder')}
                onClick={() => startCreateFolder(createIn)}
              >
                <svg width="14" height="14" viewBox="0 0 14 14" fill="none" aria-hidden="true">
                  <path
                    d="M7 1v12M1 7h12"
                    stroke="currentColor"
                    strokeWidth="1.7"
                    strokeLinecap="round"
                  />
                </svg>
              </button>
            )}
          </div>
        </div>
        <ul className="tree" role="tree" id="home-folder-tree" hidden={!showFolderTree}>
          {root && !root.usable ? (
            <li className="folder-unusable">
              <p>{t('rootUnusable')}</p>
              <button
                className="btn btn-secondary"
                onClick={() => void window.aiOffice.pickDefaultSaveDir().then(() => loadRoot())}
              >
                {t('pickSaveDir')}
              </button>
            </li>
          ) : (
            root && renderTreeNode({ path: root.path, name: root.name, hasSubfolders: true }, 0)
          )}
          {roots
            .slice(1)
            .map((r) =>
              renderTreeNode({ path: r.path, name: r.name, hasSubfolders: r.readable }, 0),
            )}
        </ul>
        {workspaceDropError && (
          <div role="alert" className="folder-unusable">
            {workspaceDropError}
          </div>
        )}
        {showFolderTree && workspaceReferences.length > 0 && (
          <div className="home-workspace-references">
            <span className="folder-panel-title">
              {/^zh/i.test(lang) ? '已添加文件' : 'Added files'}
            </span>
            {workspaceReferences.map((file) => (
              <div className="tree-row" key={file.path}>
                <button
                  className="home-workspace-reference"
                  title={`${file.path}\n${fileCapabilityLabel(fileCapability(file.name), /^zh/i.test(lang))}`}
                  onClick={() => void window.aiOffice.openPath(file.path)}
                >
                  {file.name}
                </button>
                <button
                  className="folder-more-btn"
                  title={/^zh/i.test(lang) ? '移除引用' : 'Remove reference'}
                  aria-label={`${/^zh/i.test(lang) ? '移除引用' : 'Remove reference'} ${file.name}`}
                  onClick={() =>
                    void window.aiOffice.removeWorkspaceReference(file.path).then(loadRoot)
                  }
                >
                  ×
                </button>
              </div>
            ))}
          </div>
        )}
      </div>
    )
  }

  // ── File row rendering (shared by the plain view and the folder view) ──

  function renderFileRow(entry: RecentEntry, context: 'global' | 'folder') {
    const isRenaming = renaming?.path === entry.path
    const capability = fileCapability(entry.name)
    const zh = String(lang).toLowerCase().startsWith('zh')
    const editable = editableAt(entry.path)
    const canDelete =
      context === 'folder' ? folderSelectedPaths.length === 0 : selectedPaths.length === 0
    return (
      <li className="recent-row" key={entry.path}>
        <div
          className={`recent-item${entry.missing ? ' missing' : ''}`}
          title={fileCapabilityLabel(capability, zh)}
          data-file-open={capability.open}
          data-file-read={capability.read}
          data-file-edit={capability.edit}
          role="button"
          tabIndex={0}
          draggable={!isRenaming && !entry.missing}
          onDragStart={(e) => onRowDragStart(e, dragPathsFor(entry.path, context))}
          onClick={() => {
            if (isRenaming) return
            if (entry.missing) setConfirmMissing(entry)
            else void window.aiOffice.openPath(entry.path)
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter' && event.target === event.currentTarget) {
              if (entry.missing) setConfirmMissing(entry)
              else void window.aiOffice.openPath(entry.path)
            }
          }}
        >
          <span className="col-check" onClick={(event) => event.stopPropagation()}>
            <input
              type="checkbox"
              className="row-check"
              checked={selected.has(entry.path)}
              onChange={(event) => toggleSelect(entry.path, event.target.checked)}
              aria-label={t('selectFile', { name: entry.name })}
            />
          </span>
          <span className="recent-icon">
            <FileBadge ext={entry.ext} size={24} />
          </span>
          {isRenaming ? (
            <input
              className="rename-input"
              value={renaming.value}
              autoFocus
              onFocus={(event) => event.target.select()}
              onClick={(event) => event.stopPropagation()}
              onChange={(event) => setRenaming({ path: entry.path, value: event.target.value })}
              onBlur={() => commitRename(entry)}
              onKeyDown={(event) => {
                event.stopPropagation()
                if (event.nativeEvent.isComposing) return
                if (event.key === 'Enter') commitRename(entry)
                if (event.key === 'Escape') setRenaming(null)
              }}
            />
          ) : (
            <span className="recent-name">
              {entry.name}
              {capability.edit !== 'native' && (
                <small className="file-capability-tag">
                  {capability.edit === 'import'
                    ? zh
                      ? '导入'
                      : 'Import'
                    : capability.preview === 'image'
                      ? zh
                        ? '图像'
                        : 'Image'
                      : capability.preview === 'text'
                        ? zh
                          ? '文本预览'
                          : 'Text'
                        : zh
                          ? '仅信息'
                          : 'Info'}
                </small>
              )}
            </span>
          )}
          <span className="recent-path" title={dirOf(entry.path)}>
            {locationLabel(entry.path, roots)}
          </span>
          <span className="recent-time">
            {entry.missing ? '—' : formatModified(entry.mtimeMs, i18n)}
          </span>
          <span className="recent-size">{entry.missing ? '—' : formatSize(entry.sizeBytes)}</span>
          <button
            className={`star-btn${entry.starred ? ' starred' : ''}`}
            aria-label={entry.starred ? t('unstar') : t('star')}
            onClick={(event) => {
              event.stopPropagation()
              toggleStar(entry.path)
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" aria-hidden="true">
              <path
                d="M8 1.9l1.9 3.85 4.25.62-3.07 3 .72 4.23L8 11.6l-3.8 2 .72-4.23-3.07-3 4.25-.62z"
                fill={entry.starred ? '#f5a623' : 'none'}
                stroke={entry.starred ? '#f5a623' : 'currentColor'}
                strokeWidth="1.2"
                strokeLinejoin="round"
              />
            </svg>
          </button>
          <span
            className="recent-actions"
            ref={rowMenu === entry.path ? rowMenuWrapRef : undefined}
            onClick={(event) => event.stopPropagation()}
          >
            <button
              className="more-btn"
              aria-label={t('moreActions')}
              aria-expanded={rowMenu === entry.path}
              onClick={() => setRowMenu(rowMenu === entry.path ? null : entry.path)}
            >
              <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
                <circle cx="3.2" cy="8" r="1.4" fill="currentColor" />
                <circle cx="8" cy="8" r="1.4" fill="currentColor" />
                <circle cx="12.8" cy="8" r="1.4" fill="currentColor" />
              </svg>
            </button>
            {rowMenu === entry.path && (
              <div className="row-menu" role="menu">
                <button
                  role="menuitem"
                  onClick={() => {
                    setRowMenu(null)
                    void window.aiOffice.openPath(entry.path)
                  }}
                >
                  {t('open')}
                </button>
                <button
                  role="menuitem"
                  onClick={() => {
                    setRowMenu(null)
                    void window.aiOffice.revealPath(entry.path)
                  }}
                >
                  {t('revealInFolder')}
                </button>
                <button
                  role="menuitem"
                  onClick={() => {
                    setRowMenu(null)
                    void navigator.clipboard.writeText(entry.path)
                  }}
                >
                  {t('copyPath')}
                </button>
                {canMove && editable && !entry.missing && (
                  <>
                    <div className="row-menu-divider" />
                    <button role="menuitem" onClick={() => startMove([entry.path])}>
                      {t('moveToFolder')}
                    </button>
                  </>
                )}
                {editable && (
                  <>
                    <div className="row-menu-divider" />
                    <button role="menuitem" onClick={() => startRename(entry)}>
                      {t('rename')}
                    </button>
                    <button role="menuitem" onClick={() => duplicateFile(entry.path)}>
                      {t('duplicate')}
                    </button>
                  </>
                )}
                {entry.starred && (
                  <>
                    <div className="row-menu-divider" />
                    <button
                      role="menuitem"
                      onClick={() => {
                        setRowMenu(null)
                        setGroupPicker([entry.path])
                      }}
                    >
                      {t('moveToGroup')}
                    </button>
                  </>
                )}
                {canDelete && (context === 'global' || editable) && (
                  <>
                    <div className="row-menu-divider" />
                    {context === 'global' &&
                      // same root cause as the selection bar: in the Starred
                      // view "remove from list" must unstar, not drop recents
                      (view === 'starred' ? (
                        <button role="menuitem" onClick={() => unstarSelected([entry.path])}>
                          {t('unstar')}
                        </button>
                      ) : (
                        <button role="menuitem" onClick={() => removeRecent([entry.path])}>
                          {t('removeFromList')}
                        </button>
                      ))}
                    {editable && (
                      <button
                        role="menuitem"
                        className="danger"
                        onClick={() => deleteFiles([entry.path])}
                      >
                        {t('deleteFiles')}
                      </button>
                    )}
                  </>
                )}
              </div>
            )}
          </span>
        </div>
      </li>
    )
  }

  /** sub-folder row in the folder view's table: enter on click, same … menu as the tree */
  function renderSubfolderRow(entry: FolderEntry) {
    const isRenaming = folderRenaming?.where === 'table' && folderRenaming.path === entry.path
    const editable = editableAt(entry.path)
    return (
      <li className="recent-row" key={entry.path}>
        <div
          className={`recent-item folder-item${dropTarget === entry.path ? ' drop-target' : ''}`}
          role="button"
          tabIndex={0}
          draggable={!isRenaming}
          onDragStart={(e) => onRowDragStart(e, [entry.path])}
          {...folderDropProps(entry.path, { autoExpand: false })}
          onClick={() => {
            if (isRenaming) return
            expandTo(entry.path)
            selectFolder(entry.path)
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter' && event.target === event.currentTarget) {
              expandTo(entry.path)
              selectFolder(entry.path)
            }
          }}
          onContextMenu={(e) => {
            e.preventDefault()
            setFolderMenu({
              path: entry.path,
              where: 'table',
              x: e.clientX + 2,
              y: e.clientY + 2,
              above: e.clientY + 2,
              align: 'start',
            })
          }}
        >
          <span className="col-check" aria-hidden="true" />
          <span className="recent-icon folder-badge">
            <FolderIcon size={22} />
          </span>
          {isRenaming ? (
            <input
              className="rename-input"
              value={folderRenaming.value}
              autoFocus
              onFocus={(event) => event.target.select()}
              onClick={(event) => event.stopPropagation()}
              onChange={(event) =>
                setFolderRenaming({ path: entry.path, where: 'table', value: event.target.value })
              }
              onBlur={() => void commitRenameFolder()}
              onKeyDown={(event) => {
                event.stopPropagation()
                if (event.nativeEvent.isComposing) return
                if (event.key === 'Enter') void commitRenameFolder()
                if (event.key === 'Escape') setFolderRenaming(null)
              }}
            />
          ) : (
            <span className="recent-name">{entry.name}</span>
          )}
          <span className="recent-path">{t('folderType')}</span>
          <span className="recent-time">{formatModified(entry.mtimeMs, i18n)}</span>
          <span className="recent-size">—</span>
          <span />
          <span
            className="recent-actions"
            ref={menuOpenAt('table', entry.path) ? folderMenuWrapRef : undefined}
            onClick={(event) => event.stopPropagation()}
          >
            <button
              className="more-btn"
              aria-label={t('folderMoreActions', { name: entry.name })}
              aria-expanded={menuOpenAt('table', entry.path)}
              onClick={(e) => {
                if (menuOpenAt('table', entry.path)) {
                  setFolderMenu(null)
                  return
                }
                const rect = e.currentTarget.getBoundingClientRect()
                setFolderMenu({
                  path: entry.path,
                  where: 'table',
                  x: rect.right,
                  y: rect.bottom + 4,
                  above: rect.top - 4,
                  align: 'end',
                })
              }}
            >
              <MoreDots />
            </button>
            {folderMenu && menuOpenAt('table', entry.path) && (
              <div className="folder-menu" role="menu" ref={folderMenuPopRef}>
                <button role="menuitem" onClick={()=>void createChatFromHome([entry.path])}>{zhUi?'在 AI 大狗中新建会话':'Start AI chat here'}</button>
                <button
                  role="menuitem"
                  onClick={() => {
                    setFolderMenu(null)
                    expandTo(entry.path)
                    selectFolder(entry.path)
                  }}
                >
                  {t('open')}
                </button>
                {editable && (
                  <>
                    <button role="menuitem" onClick={() => startRenameFolder(entry, 'table')}>
                      {t('rename')}
                    </button>
                    <button role="menuitem" onClick={() => startMove([entry.path])}>
                      {t('moveToFolder')}
                    </button>
                  </>
                )}
                <button
                  role="menuitem"
                  onClick={() => {
                    setFolderMenu(null)
                    void window.aiOffice.revealPath(entry.path)
                  }}
                >
                  {t('revealInFolder')}
                </button>
                <button role="menuitem" onClick={() => starFolderFiles(entry.path)}>
                  {t('starFolderFiles')}
                </button>
                {editable && (
                  <>
                    <div className="row-menu-divider" />
                    <button
                      role="menuitem"
                      className="danger"
                      onClick={() => {
                        setFolderMenu(null)
                        setConfirmDeleteFolder(entry.path)
                      }}
                    >
                      {t('deleteFolder')}
                    </button>
                  </>
                )}
              </div>
            )}
          </span>
        </div>
      </li>
    )
  }

  const renderEmpty = (hint: string, search = false) => (
    <div className="empty proj-empty">
      {search ? (
        <DogIllustration scene="search" className="home-search-empty-dog" />
      ) : (
        <svg
          className="proj-empty-icon"
          width="48"
          height="48"
          viewBox="0 0 24 24"
          fill="none"
          aria-hidden="true"
        >
          <path
            d="M6.29297 3.75H14.1729C14.4927 3.75 14.7979 3.88392 15.0146 4.11914L18.5566 7.96387C18.7512 8.17512 18.8593 8.45208 18.8594 8.73926V19.1055C18.8593 19.7376 18.346 20.25 17.7139 20.25H6.29297C5.66091 20.2499 5.14855 19.7375 5.14844 19.1055V4.89453C5.14855 4.26247 5.66091 3.75011 6.29297 3.75Z"
            stroke="currentColor"
            strokeWidth="1.5"
          />
          <path
            d="M13.8984 4V7.11C13.8984 8.15382 14.7446 9 15.7884 9H18.8984"
            stroke="currentColor"
            strokeWidth="1.5"
          />
        </svg>
      )}
      <span className="empty-hint">{hint}</span>
    </div>
  )

  // ── Folder view ────────────────────────────────────────

  const clearSearch = () => {
    setSearchQuery('')
    searchInputRef.current?.focus()
  }

  const renderSearchSettingsButton = () => (
    <button
      className="file-search-settings"
      title={t('searchJevSettings')}
      aria-label={t('searchJevSettings')}
      onClick={() => setSettingsRequest({ section: 'aiModel', block: 'rerank' })}
    >
      <svg
        width="16"
        height="16"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden="true"
      >
        <path d="M12 20V4M12 4l-4 4M12 4l4 4" />
        <path d="M3 12h6M3 16h5M3 20h4" />
      </svg>
    </button>
  )

  const renderSearchBox = () => (
    <div className={`file-search${searchActive ? ' active' : ''}`}>
      <svg width="15" height="15" viewBox="0 0 24 24" fill="none" aria-hidden="true">
        <circle cx="11" cy="11" r="7" stroke="currentColor" strokeWidth="2" />
        <path d="M20 20l-3.5-3.5" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
      </svg>
      <input
        ref={searchInputRef}
        type="search"
        value={searchQuery}
        placeholder={t('searchFilesPlaceholder')}
        aria-label={t('searchFilesPlaceholder')}
        spellCheck={false}
        onChange={(e) => setSearchQuery(e.target.value)}
        onCompositionStart={() => {
          composingRef.current = true
        }}
        onCompositionEnd={(e) => {
          composingRef.current = false
          setSearchQuery(e.currentTarget.value)
        }}
        onKeyDown={(e) => {
          if (e.key === 'Escape' && searchQuery) {
            e.stopPropagation()
            clearSearch()
          }
        }}
      />
      {searchQuery && (
        <button className="file-search-clear" aria-label={t('searchClear')} onClick={clearSearch}>
          <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
            <path
              d="M2 2l8 8M10 2l-8 8"
              stroke="currentColor"
              strokeWidth="1.6"
              strokeLinecap="round"
            />
          </svg>
        </button>
      )}
    </div>
  )

  const renderSearchRow = (hit: FileSearchHit) => (
    <li
      key={hit.path}
      className="search-row"
      role="button"
      tabIndex={0}
      onClick={() => void window.aiOffice.openPath(hit.path)}
      onKeyDown={(e) => {
        if (e.key === 'Enter') void window.aiOffice.openPath(hit.path)
      }}
    >
      <span className="recent-icon">
        <FileBadge ext={hit.ext} size={24} />
      </span>
      <div className="search-main">
        <div className="search-head">
          <span className="search-name">{highlightText(hit.name, hit.needles)}</span>
          <span className="search-path" title={dirOf(hit.path)}>
            {highlightText(locationLabel(hit.path, roots), hit.needles)}
          </span>
        </div>
        {hit.snippet && (
          <p className="search-snippet">
            {hit.snippet.map((part, i) =>
              part.hit ? (
                <mark key={i} className="search-hit">
                  {part.text}
                </mark>
              ) : (
                <span key={i}>{part.text}</span>
              ),
            )}
          </p>
        )}
      </div>
      <span className="search-time">{formatModified(hit.mtimeMs, i18n)}</span>
    </li>
  )

  const renderSearchResults = () => {
    const page = searchPage
    const busy = !!page && (page.index.pending > 0 || page.index.scanning)
    return (
      <div className="search-results" aria-live="polite">
        {busy && (
          <div className="search-status">
            <span className="load-more-spinner" />
            {t('searchIndexing', { n: page.index.pending })}
          </div>
        )}
        {page && page.hits.length === 0 && !busy
          ? renderEmpty(t('searchNoResults', { q }), true)
          : page && (
              <ul className="search-list">{orderedSearchHits(page.hits).map(renderSearchRow)}</ul>
            )}
      </div>
    )
  }

  const rerankApplied = rerank && rerank.key === rerankKey ? rerank.result : null

  /** judged hits in Jev's order, then the rest in local order */
  const orderedSearchHits = (hits: readonly FileSearchHit[]): FileSearchHit[] => {
    if (!rerankApplied) return [...hits]
    const rank = new Map(rerankApplied.order.map((path, i) => [path, i]))
    return [...hits].sort((a, b) => (rank.get(a.path) ?? Infinity) - (rank.get(b.path) ?? Infinity))
  }

  const renderSearchHeading = () => {
    const total = searchPage?.total ?? 0
    return (
      <div className="recents-heading">
        {rerankApplied && (
          <span className="search-rerank-badge" title={t('searchRerankedBy')}>
            Jev
          </span>
        )}
        <span className="file-count">
          {t(total === 1 ? 'searchResultCountOne' : 'searchResultCount', { n: total })}
        </span>
      </div>
    )
  }

  function renderFolderContent() {
    if (roots.length === 0) return null
    const total = folderSubfolders.length + folderFiles.length
    const sortedFiles = fileSort === 'oldest' ? [...folderFiles].reverse() : folderFiles
    return (
      <main className="content">
        <section className="quick-start" aria-label={t('secQuickStart')}>
          <div className="section-head">
            <span className="section-label">{t('secQuickStart')}</span>
            <button className="quick-open-link" onClick={() => void window.aiOffice.browse()}>{t('openLocal')}</button>
          </div>
          {renderQuickCards()}
        </section>

        <section className="recents" aria-label={t('folders')}>
          <div className="recents-toolbar">
            <button
              className="selection-action"
              onClick={()=>{if(selectedFolder)void createChatFromHome([selectedFolder,...folderSelectedPaths])}}
            >
              {/^zh/i.test(lang) ? '\u5728 AI \u5927\u72d7\u4e2d\u4f7f\u7528' : 'Use in AI BigDog'}
            </button>

              {folderSelectedPaths.length > 0 ? (
              <div className="selection-bar">
                <span className="selection-count">
                  {t('selectedCount', { n: folderSelectedPaths.length })}
                </span>
                {selectedFolder && editableAt(selectedFolder) && (
                  <>
                    <button
                      className="selection-action"
                      onClick={() => startMove(folderSelectedPaths)}
                    >
                      {t('moveToFolder')}
                    </button>
                    <button
                      className="selection-action danger"
                      onClick={() => deleteFiles(folderSelectedPaths)}
                    >
                      {t('deleteFiles')}
                    </button>
                  </>
                )}
                <button className="selection-action" onClick={() => setSelected(new Set())}>
                  {t('cancel')}
                </button>
              </div>
            ) : (
              <div className="filter-pills" role="tablist" aria-label={t('filterAria')}>
                {FILTERS.map((f) => (
                  <button
                    key={f.key}
                    className={`filter-pill${filter === f.key ? ' active' : ''}`}
                    onClick={() => changeFilter(f.key)}
                  >
                    {f.key === 'image'
                      ? String(lang).toLowerCase().startsWith('zh')
                        ? '图片'
                        : 'Images'
                      : t(f.label)}
                  </button>
                ))}
              </div>
            )}
            <div className="file-search-group">
              {renderSearchBox()}
              {renderSearchSettingsButton()}
            </div>
            {searchActive ? (
              renderSearchHeading()
            ) : (
              <div className="recents-heading folder-heading">
                <span className="file-count">
                  {t(total === 1 ? 'itemCountOne' : 'itemCount', { n: total })}
                </span>
              </div>
            )}
          </div>

          {searchActive ? (
            renderSearchResults()
          ) : total === 0 ? (
            renderEmpty(filter === 'all' ? t('emptyFolder') : t('emptyFiltered'))
          ) : (
            <div
              className={`recent-table${folderSelectedPaths.length > 0 ? ' has-selection' : ''}`}
            >
              <div className="recent-columns">
                <span className="col-check">
                  <input
                    type="checkbox"
                    checked={folderAllSelected}
                    disabled={folderFiles.length === 0}
                    onChange={toggleSelectAllFolder}
                    aria-label={t('selectAll')}
                  />
                </span>
                <span className="col-name">{t('colName')}</span>
                <span className="col-path">{t('colLocation')}</span>
                {renderModifiedHeader()}
                <span className="col-size">{t('colSize')}</span>
                <span />
                <span />
              </div>
              <ul className="recent-list">
                {folderSubfolders.map((entry) => renderSubfolderRow(entry))}
                {sortedFiles.map((entry) => renderFileRow(entry, 'folder'))}
              </ul>
            </div>
          )}
        </section>
      </main>
    )
  }

  // ── Plain view ────────────────────────────────────────

  function renderGlobalContent() {
    const now = new Date()
    const hour = now.getHours()
    const greetKey =
      hour < 6
        ? 'greetEvening'
        : hour < 12
          ? 'greetMorning'
          : hour < 18
            ? 'greetAfternoon'
            : 'greetEvening'
    const cjk = lang === 'zh' || lang === 'zh-TW' || lang === 'ja'
    const zh = lang.startsWith('zh')
    const greeting = `${t(greetKey)}${accountName ? (cjk ? '，' : ', ') + accountName : ''}`
    const startFromHome = (raw?: string) => {
      const text = (raw ?? homePrompt).trim()
      if (text) {
        setGuideDraft({ text })
        setHomePrompt('')
      }
      launchAssistant()
    }
    return (
      <main className="content">
        <section className="quick-start" aria-label={t('secQuickStart')}>
          <div className="home-hero">
            <div className="home-hero-copy">
              <h1 className="hero-title">
                <span className="hero-greeting">{greeting}</span>
                <span className="hero-ask">{t(greetAskKey)}</span>
              </h1>
              <form
                className="home-command-box"
                {...chatDropProps(true)}
                onSubmit={(e) => {
                  e.preventDefault()
                  startFromHome()
                }}
              >
                <img className="home-command-icon" src={chatIcon} alt="" aria-hidden="true" />
                <input
                  type="text"
                  className="home-command-input"
                  value={homePrompt}
                  onChange={(e) => setHomePrompt(e.target.value)}
                  placeholder={
                    zh
                      ? '输入任务，拖入文件或文件夹新建会话…'
                      : 'Type a task or drop files or a folder to start a chat…'
                  }
                  aria-label={zh ? '输入任务直接开工' : 'Start a task with BigDog'}
                />
                <button type="submit" className="desk-action home-command-submit">
                  <span>{zh ? '开始' : 'Start'}</span>
                  <GoIcon aria-hidden="true" />
                </button>
              </form>
            </div>
            <WelcomeArt hidden={searchActive} />
          </div>
          {renderQuickCards()}
        </section>

          <section
            className="recents"
            aria-label={view === 'recent' ? t('secRecent') : t('secStarred')}
          >
            <div className="recents-toolbar">
              {selectedPaths.length > 0 ? (
                <div className="selection-bar">
                  <span className="selection-count">
                    {t('selectedCount', { n: selectedPaths.length })}
                  </span>
                  {canMove && (
                    <button className="selection-action" onClick={() => startMove(selectedPaths)}>
                      {t('moveToFolder')}
                    </button>
                  )}
                  {view === 'starred' ? (
                    // every Starred-view row is a favorite, so the selection
                    // action unstars; removeRecent there kept the stars and the
                    // rows came straight back on refresh
                    <button
                      className="selection-action"
                      onClick={() => unstarSelected(selectedPaths)}
                    >
                      {t('unstar')}
                    </button>
                  ) : (
                    <button className="selection-action" onClick={() => removeRecent(selectedPaths)}>
                      {t('removeFromList')}
                    </button>
                  )}
                  <button
                    className="selection-action danger"
                    onClick={() => deleteFiles(selectedPaths)}
                  >
                    {t('deleteFiles')}
                  </button>
                  <button className="selection-action" onClick={() => setSelected(new Set())}>
                    {t('cancel')}
                  </button>
                </div>
              ) : (
                <>
                  {searchActive ? (
                    renderSearchHeading()
                  ) : (
                    <div className="recents-heading">
                      <span className="section-label">
                        {view === 'recent' ? t('secRecent') : t('secStarred')}
                      </span>
                      <span className="file-count">{fileCountLabel(listTotal, lang, t)}</span>
                    </div>
                  )}
                  <div className="toolbar-filters">
                    <div className="filter-pills" role="tablist" aria-label={t('filterAria')}>
                      {FILTERS.map((f) => (
                        <button
                          key={f.key}
                          className={`filter-pill${filter === f.key ? ' active' : ''}`}
                          onClick={() => changeFilter(f.key)}
                        >
                          {f.key === 'image'
                            ? String(lang).toLowerCase().startsWith('zh')
                              ? '图片'
                              : 'Images'
                            : t(f.label)}
                        </button>
                      ))}
                    </div>
                    {view === 'starred' && starredGroups.length > 0 && (
                      // the group pills refine the Starred view further; the type
                      // pills above them keep working on the group-scoped list
                      <div className="filter-pills" role="tablist" aria-label={t('groupFilterAria')}>
                        <button
                          className={`filter-pill${groupFilter === null ? ' active' : ''}`}
                          onClick={() => changeGroupFilter(null)}
                        >
                          {t('filterAll')}
                        </button>
                        {starredGroups.map((g) => (
                          <button
                            key={g}
                            className={`filter-pill${groupFilter === g ? ' active' : ''}`}
                            onClick={() => changeGroupFilter(g)}
                          >
                            {g}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                </>
              )}
              <div className="file-search-group">
                {renderSearchBox()}
                {renderSearchSettingsButton()}
              </div>
            </div>

            {searchActive ? (
              renderSearchResults()
            ) : entries.length === 0 ? (
              renderEmpty(
                view === 'starred'
                  ? t('emptyStarred')
                  : navCounts.recent === 0
                    ? t('emptyRecent')
                    : t('emptyFiltered'),
              )
            ) : (
              <div className={`recent-table${selectedPaths.length > 0 ? ' has-selection' : ''}`}>
                <div className="recent-columns">
                  <span className="col-check">
                    <input
                      type="checkbox"
                      checked={allSelected}
                      onChange={toggleSelectAll}
                      aria-label={t('selectAll')}
                    />
                  </span>
                  <span className="col-name">{t('colName')}</span>
                  <span className="col-path">{t('colLocation')}</span>
                  {renderModifiedHeader()}
                  <span className="col-size">{t('colSize')}</span>
                  <span />
                  <span />
                </div>
                <ul className="recent-list">
                  {(fileSort === 'oldest' ? [...entries].reverse() : entries).map((entry) =>
                    renderFileRow(entry, 'global'),
                  )}
                </ul>
                {hasMore && (
                  <div ref={sentinelRef} className="load-more" aria-hidden="true">
                    <span className="load-more-spinner" />
                  </div>
                )}
              </div>
            )}
          </section>
      </main>
    )
  }

  const movingDirs = (paths: string[]) =>
    paths.filter((p) => {
      // a folder being moved: its own listing is cached, or it is a known sub-folder
      if (listings.has(p)) return true
      const parent = listings.get(dirOf(p))
      return parent?.folders.some((f) => f.path === p) ?? false
    })

  const activeNav = !selectedFolder && !cloudMode ? (botMode ? 'bot' : askMode ? 'ask' : view) : null
  function launchAssistant() {
    setBotMode(false)
    setAiVisited(true)
    setAskMode(true)
    setSelectedFolder(null)
    setCloudMode(false)
    setSelected(new Set())
    setRowMenu(null)
  }


  const onSidebarResizeStart = (e: ReactPointerEvent<HTMLDivElement>) => {
    const startX = e.clientX
    const startW = sidebarRef.current?.getBoundingClientRect().width ?? SIDEBAR_MIN_WIDTH
    const sign = getComputedStyle(e.currentTarget).direction === 'rtl' ? -1 : 1
    const el = e.currentTarget
    el.setPointerCapture(e.pointerId)
    let next = startW
    const move = (ev: PointerEvent) => {
      next = Math.min(
        SIDEBAR_MAX_WIDTH,
        Math.max(SIDEBAR_MIN_WIDTH, startW + sign * (ev.clientX - startX)),
      )
      setSidebarWidth(next)
    }
    const up = () => {
      el.removeEventListener('pointermove', move)
      el.removeEventListener('pointerup', up)
      try {
        localStorage.setItem(SIDEBAR_WIDTH_KEY, String(Math.round(next)))
      } catch {
        // quota / private mode: the width lasts for this session only
      }
    }
    el.addEventListener('pointermove', move)
    el.addEventListener('pointerup', up)
  }

  const isWorkspaceView = (askMode || botMode) && !selectedFolder && !cloudMode
  const isRail =
    sidebarMode === 'rail' || (sidebarMode === 'auto' && isWorkspaceView)
  const toggleSidebarRail = () => {
    setSidebarMode(isRail ? 'expanded' : 'rail')
  }
  const zhUi = lang.startsWith('zh')

  return (
    <div className={`home${isRail ? ' has-rail' : ''}`}>
      <aside
        className={`sidebar${isRail ? ' is-rail' : ''}`}
        ref={sidebarRef}
        style={isRail || sidebarWidth === null ? undefined : { width: sidebarWidth }}
      >
        <div className="sidebar-logo">
          <button
            type="button"
            className="sidebar-brand-btn"
            aria-label={isRail ? (zhUi ? '展开导航栏' : 'Expand sidebar') : '大狗Office'}
            data-tip={isRail ? (zhUi ? '展开导航栏' : 'Expand sidebar') : undefined}
            onClick={() => {
              if (isRail) setSidebarMode('expanded')
              else changeView('recent')
            }}
          >
            <img className="brand-app-icon" src={appIcon} alt="" aria-hidden="true" />
            <span className="brand-wordmark">大狗Office</span>
          </button>
          <div className="sidebar-head-actions">
            <button
              type="button"
              className="home-guide-link"
              aria-label={zhUi ? '快速上手' : 'Get started'}
              data-tip={zhUi ? '快速上手' : 'Get started'}
              onClick={() => startDesktopGuide()}
            >
              <LearnNavIcon aria-hidden="true" />
            </button>
            <button
              type="button"
              className="sidebar-rail-toggle"
              aria-label={isRail ? (zhUi ? '展开导航栏' : 'Expand sidebar') : zhUi ? '收起为图标轨' : 'Collapse sidebar'}
              data-tip={isRail ? (zhUi ? '展开导航栏' : 'Expand sidebar') : zhUi ? '收起为图标轨' : 'Collapse sidebar'}
              onClick={toggleSidebarRail}
            >
              {isRail ? <RailExpandIcon aria-hidden="true" /> : <RailCollapseIcon aria-hidden="true" />}
            </button>
          </div>
        </div>
        <nav className="sidebar-nav">
          <button
            className={`nav-item${activeNav === 'recent' ? ' active' : ''}`}
            aria-current={activeNav === 'recent' ? 'page' : undefined}
            data-tip={isRail ? t('navRecent') : undefined}
            onClick={() => {
              if (sidebarMode === 'expanded') setSidebarMode('auto')
              changeView('recent')
            }}
          >
            <RecentNavIcon aria-hidden="true"/>
            <span className="nav-label">{t('navRecent')}</span>
            <span className="nav-count">{navCounts.recent}</span>
          </button>
          <button
            className={`nav-item${activeNav === 'starred' ? ' active' : ''}`}
            aria-current={activeNav === 'starred' ? 'page' : undefined}
            data-tip={isRail ? t('navStarred') : undefined}
            onClick={() => {
              if (sidebarMode === 'expanded') setSidebarMode('auto')
              changeView('starred')
            }}
          >
            <StarNavIcon aria-hidden="true"/>
            <span className="nav-label">{t('navStarred')}</span>
            <span className="nav-count">{navCounts.starred}</span>
          </button>
          <button
            className={`nav-item${activeNav === 'ask' ? ' active' : ''}`}
            aria-current={activeNav === 'ask' ? 'page' : undefined}
            data-ai-chat-drop=""
            {...chatDropProps()}
            onClick={launchAssistant}
          >
            <img src={chatIcon} width="16" height="16" aria-hidden="true" alt="" />
            <span className="nav-label">{t('navAsk')}</span>
          </button>
          {botEnabled && <button type="button" className={`nav-item${activeNav === 'bot' ? ' active' : ''}`}
            aria-current={activeNav === 'bot' ? 'page' : undefined}
            onClick={() => window.dispatchEvent(new Event('bigdog-bot-open'))}>
            <BotNavIcon aria-hidden="true"/><span className="nav-label">{lang.startsWith('zh') ? '大狗 Bot' : 'BigDog Bot'}</span>
            {botAttention > 0 && <span className="bot-nav-count" aria-label={lang.startsWith('zh')?'需要你':'Needs you'}>{botAttention}</span>}
          </button>}
          {loggedIn && (
            <button
              className={`nav-item${cloudMode && !selectedFolder ? ' active' : ''}`}
              onClick={() => {
                setCloudMode(true)
                setBotMode(false)
                setAskMode(false)
                setSelectedFolder(null)
                setSelected(new Set())
                setRowMenu(null)
              }}
            >
              <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <path
                  d="M8 1.8l1.55 4.65L14.2 8l-4.65 1.55L8 14.2 6.45 9.55 1.8 8l4.65-1.55z"
                  stroke="currentColor"
                  strokeWidth="1.3"
                  strokeLinejoin="round"
                />
              </svg>
              <span className="nav-label">{t('navCloud')}</span>
              <svg
                className="nav-external"
                width="13"
                height="13"
                viewBox="0 0 16 16"
                fill="none"
                aria-hidden="true"
              >
                <path
                  d="M6.5 3.5H4a1.5 1.5 0 0 0-1.5 1.5v7A1.5 1.5 0 0 0 4 13.5h7A1.5 1.5 0 0 0 12.5 12V9.5M9.5 2.5h4v4M13 3l-5.5 5.5"
                  stroke="currentColor"
                  strokeWidth="1.3"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </button>
          )}
        </nav>
        <div className="sidebar-divider" />
        {renderFolderPanel()}
        <AccountEntry
          onStatusChange={handleAccountStatus}
          onFileSearchSettingsChange={() => setRerankSettingsTick((n) => n + 1)}
          openRequest={settingsRequest}
        />
      </aside>
      <div className="sidebar-resizer" onPointerDown={onSidebarResizeStart} />
      {!botMode && (aiVisited || askMode) && (
        <div className="ai-bigdog-main" hidden={!askMode || !!selectedFolder || cloudMode}>
          <WorkspaceChat
            presentation="home"
            requestedSession={requestedSession}
            guideDraft={guideDraft}
            consumeGuideDraft={()=>setGuideDraft(undefined)}
            onClose={() => changeView('recent')}
            onOpenModelSettings={() => setSettingsRequest({ section: 'aiModel' })}
          />
        </div>
      )}
      {botMode && botEnabled ? (
        <BotHome
          onClose={() => {
            setBotNoticeOpen(0)
            changeView('recent')
          }}
          noticeOpen={botNoticeOpen}
          onModels={() => setSettingsRequest({ section: 'aiModel' })}
          onWechatSettings={() => setSettingsRequest({ section: 'experiments' })}
        />
      ) : selectedFolder && rootOf(selectedFolder, roots)?.readable ? (
        renderFolderContent()
      ) : askMode ? null : cloudMode ? (
        <CloudProjectsView />
      ) : (
        renderGlobalContent()
      )}
      {allowStarPrompt && (activeNav === 'recent' || activeNav === 'starred') && !searchActive &&
        !confirmDelete && !confirmDeleteFolder && !confirmMissing && <StarPromptCard />}
      {confirmDelete && (
        <div className="modal-overlay" onClick={() => setConfirmDelete(null)}>
          <div
            className="modal"
            role="dialog"
            aria-modal="true"
            aria-label={t('deleteModalTitle')}
            onClick={(event) => event.stopPropagation()}
          >
            <h3>{t('deleteModalTitle')}</h3>
            <p>
              {confirmDelete.length === 1
                ? t('deleteConfirmOne', { name: fileName(confirmDelete[0]) })
                : t('deleteConfirmMany', { n: confirmDelete.length })}
            </p>
            {confirmDelete.length > 1 && (
              <ul className="modal-file-list">
                {confirmDelete.slice(0, 6).map((p) => (
                  <li key={p}>{fileName(p)}</li>
                ))}
                {confirmDelete.length > 6 && (
                  <li>{t('deleteMoreCount', { n: confirmDelete.length })}</li>
                )}
              </ul>
            )}
            <div className="modal-buttons">
              <button
                className="btn btn-secondary"
                autoFocus
                onClick={() => setConfirmDelete(null)}
              >
                {t('cancel')}
              </button>
              <button className="btn btn-danger" onClick={confirmDeleteNow}>
                {t('delete')}
              </button>
            </div>
          </div>
        </div>
      )}

      {confirmDeleteFolder && (
        <div className="modal-overlay" onClick={() => setConfirmDeleteFolder(null)}>
          <div
            className="modal"
            role="dialog"
            aria-modal="true"
            aria-label={t('deleteFolderTitle')}
            onClick={(event) => event.stopPropagation()}
          >
            <h3>{t('deleteFolderTitle')}</h3>
            <p>{t('deleteFolderConfirm', { name: fileName(confirmDeleteFolder) })}</p>
            <div className="modal-buttons">
              <button
                className="btn btn-secondary"
                autoFocus
                onClick={() => setConfirmDeleteFolder(null)}
              >
                {t('cancel')}
              </button>
              <button className="btn btn-danger" onClick={() => void confirmDeleteFolderNow()}>
                {t('delete')}
              </button>
            </div>
          </div>
        </div>
      )}

      {confirmMissing && (
        <div className="modal-overlay" onClick={() => setConfirmMissing(null)}>
          <div
            className="modal"
            role="dialog"
            aria-modal="true"
            aria-label={t('missingFileTitle')}
            onClick={(event) => event.stopPropagation()}
          >
            <h3>{t('missingFileTitle')}</h3>
            <p>{t('missingFileBody', { name: confirmMissing.name })}</p>
            <div className="modal-buttons">
              <button
                className="btn btn-secondary"
                autoFocus
                onClick={() => setConfirmMissing(null)}
              >
                {t('cancel')}
              </button>
              <button
                className="btn btn-danger"
                onClick={() => {
                  // main drops the star of an unavailable entry with the row
                  removeRecent([confirmMissing.path])
                  setConfirmMissing(null)
                }}
              >
                {t('removeFromList')}
              </button>
            </div>
          </div>
        </div>
      )}

      {movePicker && canMove && (
        <FolderPicker
          roots={roots}
          currentDirs={new Set(movePicker.map(dirOf))}
          movingDirs={movingDirs(movePicker)}
          count={movePicker.length}
          onCancel={() => setMovePicker(null)}
          onPick={(dir) => void doMove(movePicker, dir, 'ask')}
        />
      )}

      {groupPicker && (
        <GroupPicker
          groups={starredGroups}
          count={groupPicker.length}
          onCancel={() => setGroupPicker(null)}
          onPick={(group) => assignGroup(groupPicker, group)}
          onCreate={(name) => assignGroup(groupPicker, name)}
          onRemove={() => assignGroup(groupPicker, null)}
        />
      )}

      {conflict && (
        <ConflictPrompt
          names={conflict.paths.map(fileName)}
          onChoose={(policy) => {
            if (policy === 'skip') setConflict(null)
            else void doMove(conflict.paths, conflict.targetDir, policy)
          }}
        />
      )}

      <DropToOpenOverlay />
    </div>
  )
}

import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { canDropInChat, droppedPaths } from './workspace-drag'
import {
  Add16Regular,
  ArrowCollapseAll16Regular,
  ArrowExpandAll16Regular,
  Chat16Regular,
  ChevronRight16Regular,
  Delete16Regular,
  Dismiss16Regular,
  Edit16Regular,
  Folder16Regular,
  FolderOpen16Regular,
  MoreHorizontal16Regular,
  Search16Regular,
  Settings16Regular,
} from '@fluentui/react-icons'
import { useDismissablePopover } from '@genoffice/ui'
import type { AgentSessionSummary } from '../../shared/workspace-agent-api'
import {
  navigationKey,
  sessionProjectKey as projectKey,
  sessionBranchKey as branchKey,
  setNavigationOpen,
  useNavigationDisclosure,
  useNavigationSearch,
} from './navigation-disclosure'
import { placeFolderMenu, type FolderMenuAnchor } from './folder-menu-position'
import { sessionTreeRows } from './session-tree'
import { workspaceSessionTitle } from './workspace-chat-strings'
import './ai-navigation.css'

export const historySection = navigationKey('history')
const groupKey = (session: AgentSessionSummary) =>
  session.project?.id ?? 'workspace:' + session.workspaceId

function formatSessionTime(iso: string, zh: boolean): string {
  const ms = Date.parse(iso)
  if (!Number.isFinite(ms)) return ''
  const diffMin = Math.max(0, Math.floor((Date.now() - ms) / 60000))
  if (diffMin < 1) return zh ? '刚刚' : 'Just now'
  if (diffMin < 60) return zh ? `${diffMin}分钟前` : `${diffMin}m`
  const diffHr = Math.floor(diffMin / 60)
  if (diffHr < 24) return zh ? `${diffHr}小时前` : `${diffHr}h`
  const diffDay = Math.floor(diffHr / 24)
  if (diffDay === 1) return zh ? '昨天' : 'Yesterday'
  if (diffDay < 7) return zh ? `${diffDay}天前` : `${diffDay}d`
  const d = new Date(ms)
  return `${d.getMonth() + 1}/${d.getDate()}`
}

export function WorkspaceSessionHistory({
  panelId,
  sessions,
  activeId,
  lang,
  busy,
  creating,
  showing,
  hidden = false,
  onSelect,
  onCreate,
  onAction,
  onInlineRename,
  onDropPaths,
  onStartFolder,
  onManage,
}: {
  sessions: AgentSessionSummary[]
  panelId?:string
  activeId: string | null
  lang: string
  busy: boolean
  creating: boolean
  showing: boolean
  hidden?: boolean
  onSelect(session: AgentSessionSummary): void
  onDropPaths?(paths: string[], target: AgentSessionSummary): void
  onStartFolder?(path: string): void
  onCreate(): Promise<AgentSessionSummary | undefined>
  onAction(kind: 'rename' | 'delete', session: AgentSessionSummary, opener: HTMLButtonElement): void
  onInlineRename?: (session: AgentSessionSummary, title: string) => Promise<void>
  onManage?: ((opener: HTMLButtonElement, sessionId?: string) => void) | undefined
}) {
  const zh = lang.startsWith('zh'),
    open = useNavigationDisclosure(),
    region = useId()
  const { query, filter, setQuery, expanded: treeOpen, setExpanded } = useNavigationSearch(open)
  const [menu, setMenu] = useState<{
    session: AgentSessionSummary
    anchor: FolderMenuAnchor
    opener: HTMLButtonElement
  } | null>(null)
  const [editing, setEditing] = useState<{ id: string; value: string; error?: string } | null>(null)
  const [savingEdit, setSavingEdit] = useState(false)
  const savingEditRef = useRef(false)
  const cancelEditRef = useRef(false)
  const editInputRef = useRef<HTMLInputElement>(null)
  const menuRef = useRef<HTMLDivElement>(null)

  const groups = useMemo(() => {
    const grouped = new Map<string, { id: string; name: string; items: AgentSessionSummary[] }>()
    for (const s of sessions) {
      const id = groupKey(s)
      const name =
        id === 'default' && s.project?.name === 'Unassigned'
          ? zh
            ? '未分类'
            : 'Unassigned'
          : s.project?.name || (zh ? '工作区' : 'Workspace')
      const group = grouped.get(id) ?? { id, name, items: [] }
      group.items.push(s)
      grouped.set(id, group)
    }
    return [...grouped.values()]
  }, [sessions, zh])

  const visibleGroups = useMemo(
    () =>
      groups
        .map((g) => {
          const groupMatch = g.name.toLocaleLowerCase().includes(filter)
          const matches = (s: AgentSessionSummary) =>
            groupMatch || workspaceSessionTitle(s.title, lang).toLocaleLowerCase().includes(filter)
          const rows = sessionTreeRows(
            g.items,
            (id) => treeOpen(branchKey(id)),
            filter ? matches : undefined,
          )
          return { ...g, rows, count: filter ? g.items.filter(matches).length : g.items.length }
        })
        .filter((g) => g.rows.length),
    [groups, filter, lang, treeOpen],
  )

  // Skip the redundant single-folder header when all sessions live in the default/unassigned bucket.
  const flattenSingleDefault =
    visibleGroups.length === 1 &&
    (visibleGroups[0]!.id === 'default' || visibleGroups[0]!.id.startsWith('workspace:'))

  const visibleMenu =
    showing &&
    !hidden &&
    menu &&
    visibleGroups.some(
      (g) =>
        (flattenSingleDefault || treeOpen(projectKey(g.id))) &&
        g.rows.some((r) => r.meta.id === menu.session.id),
    )
      ? menu
      : null
  const menuSession = visibleMenu
    ? sessions.find((s) => s.id === visibleMenu.session.id)
    : undefined

  useEffect(() => {
    if (menu && !visibleMenu) setMenu(null)
  }, [menu, visibleMenu])

  useEffect(() => {
    if (editing?.id) {
      const input = editInputRef.current
      if (input) {
        input.focus({ preventScroll: true })
        input.select()
      }
    }
  }, [editing?.id])

  const anyExpanded = visibleGroups.some((g) => treeOpen(projectKey(g.id)))
  useDismissablePopover(!!visibleMenu, () => setMenu(null), {
    inside: () => [menuRef.current, menu?.opener],
  })

  useLayoutEffect(() => {
    if (!visibleMenu || !menuRef.current) return
    const el = menuRef.current
    const pos = placeFolderMenu(visibleMenu.anchor, el.getBoundingClientRect(), {
      width: window.innerWidth,
      height: window.innerHeight,
    })
    el.style.left = pos.left + 'px'
    el.style.top = pos.top + 'px'
    el.querySelector('button')?.focus({ preventScroll: true })
    const close = () => setMenu(null)
    window.addEventListener('resize', close)
    return () => window.removeEventListener('resize', close)
  }, [visibleMenu])

  const create = async () => {
    setEditing(null)
    const s = await onCreate()
    if (s) {
      setQuery('')
      setNavigationOpen([historySection, projectKey(groupKey(s))], true)
    }
  }

  const startRename = (session: AgentSessionSummary, opener: HTMLButtonElement) => {
    if (onInlineRename) {
      cancelEditRef.current = false
      setEditing({ id: session.id, value: workspaceSessionTitle(session.title, lang) })
      return
    }
    onAction('rename', session, opener)
  }

  const commitInlineRename = async (session: AgentSessionSummary) => {
    if (cancelEditRef.current) {
      cancelEditRef.current = false
      return
    }
    if (!editing || !onInlineRename || savingEditRef.current) return
    const trimmed = editing.value.trim()
    if (!trimmed || trimmed === workspaceSessionTitle(session.title, lang)) {
      setEditing(null)
      return
    }
    savingEditRef.current = true
    setSavingEdit(true)
    try {
      await onInlineRename(session, trimmed)
      setEditing(null)
    } catch (cause) {
      setEditing((cur) =>
        cur ? { ...cur, error: cause instanceof Error ? cause.message : String(cause) } : null,
      )
    } finally {
      savingEditRef.current = false
      setSavingEdit(false)
    }
  }

  const more = zh ? '更多操作' : 'More actions'

  const renderSessionRow = ({
    meta: s,
    depth,
    hasChildren,
  }: {
    meta: AgentSessionSummary
    depth: number
    hasChildren: boolean
  }) => {
    const title = workspaceSessionTitle(s.title, lang),
      k = branchKey(s.id),
      childOpen = treeOpen(k)
    const isEditing = editing?.id === s.id
    const timeText = formatSessionTime(s.updatedAt, zh)
    const metaText = [
      timeText,
      s.messageCount > 0 ? (zh ? `${s.messageCount} 条` : `${s.messageCount} msg`) : '',
    ]
      .filter(Boolean)
      .join(' · ')

    if (isEditing) {
      return (
        <div
          key={s.id}
          className="workspace-chat-session ai-nav-session ai-nav-session-editing"
          style={{ paddingInlineStart: Math.min(depth, 8) * 12 }}
        >
          <form
            className="ai-nav-inline-rename"
            onSubmit={(e) => {
              e.preventDefault()
              void commitInlineRename(s)
            }}
          >
            <input
              ref={editInputRef}
              value={editing.value}
              maxLength={160}
              disabled={savingEdit}
              aria-label={zh ? '重命名会话' : 'Rename conversation'}
              onChange={(e) => setEditing({ id: s.id, value: e.target.value })}
              onBlur={() => {
                if (!savingEdit) void commitInlineRename(s)
              }}
              onKeyDown={(e) => {
                if (e.key === 'Escape' && !e.nativeEvent.isComposing) {
                  e.preventDefault()
                  e.stopPropagation()
                  cancelEditRef.current = true
                  setEditing(null)
                }
              }}
            />
            {editing.error && (
              <small className="ai-nav-inline-error" role="alert">
                {editing.error}
              </small>
            )}
          </form>
        </div>
      )
    }

    return (
      <div
        key={s.id}
        className={'workspace-chat-session ai-nav-session' + (s.id === activeId ? ' active' : '')}
        data-chat-id={s.id}
        onDragOver={(e) => {
          if (!onDropPaths || !canDropInChat(e.dataTransfer)) return
          e.preventDefault()
          e.stopPropagation()
          e.dataTransfer.dropEffect = creating || s.status === 'running' ? 'none' : 'copy'
          if (!creating && s.status !== 'running') e.currentTarget.dataset.chatOver = 'true'
        }}
        onDragLeave={(e) => {
          if (!e.currentTarget.contains(e.relatedTarget as Node | null))
            delete e.currentTarget.dataset.chatOver
        }}
        onDrop={(e) => {
          if (!onDropPaths || !canDropInChat(e.dataTransfer)) return
          e.preventDefault()
          e.stopPropagation()
          delete e.currentTarget.dataset.chatOver
          if (!creating && s.status !== 'running') onDropPaths(droppedPaths(e.dataTransfer), s)
        }}
        style={{ paddingInlineStart: Math.min(depth, 8) * 12 }}
        onContextMenu={(e) => {
          e.preventDefault()
          const opener = e.currentTarget.querySelector<HTMLButtonElement>('.ai-nav-more')
          if (opener && !busy)
            setMenu({
              session: s,
              opener,
              anchor: { x: e.clientX, y: e.clientY, above: e.clientY },
            })
        }}
      >
        {hasChildren ? (
          <button
            type="button"
            className="ai-nav-branch"
            aria-label={
              (childOpen ? (zh ? '收起' : 'Collapse') : zh ? '展开' : 'Expand') + ' ' + title
            }
            aria-expanded={childOpen}
            onClick={() => setExpanded([k], !childOpen)}
          >
            <ChevronRight16Regular className="ai-nav-chevron" />
          </button>
        ) : (
          <Chat16Regular className="ai-nav-leaf" aria-hidden="true" />
        )}
        <button
          type="button"
          className="workspace-chat-session-main"
          aria-current={s.id === activeId ? 'page' : undefined}
          title={title}
          onClick={() => {
            setMenu(null)
            onSelect(s)
          }}
        >
          <span className="workspace-chat-session-row-top">
            <span className="workspace-chat-session-name">{title}</span>
            {s.status === 'running' ? (
              <span className="ai-nav-running">{zh ? '运行中' : 'Running'}</span>
            ) : s.phase === 'waiting_user' ? (
              <span className="ai-nav-running">{zh ? '待回复' : 'Reply needed'}</span>
            ) : s.phase === 'error' || s.phase === 'interrupted' ? (
              <span className="ai-nav-running agent-session-attention">
                {zh ? '待处理' : 'Review'}
              </span>
            ) : s.phase === 'paused' ? (
              <span className="ai-nav-running">{zh ? '已暂停' : 'Paused'}</span>
            ) : null}
          </span>
          {metaText && <span className="workspace-chat-session-meta">{metaText}</span>}
        </button>
        <button
          type="button"
          className="ai-nav-icon ai-nav-more"
          disabled={busy}
          aria-haspopup="menu"
          aria-expanded={visibleMenu?.session.id === s.id}
          aria-label={more + ' · ' + title}
          title={more}
          onClick={(e) => {
            if (menu?.session.id === s.id) {
              setMenu(null)
              return
            }
            const opener = e.currentTarget,
              rect = opener.getBoundingClientRect()
            setMenu({
              session: s,
              opener,
              anchor: {
                x: rect.right,
                y: rect.bottom + 3,
                above: rect.top - 3,
                align: 'end',
              },
            })
          }}
        >
          <MoreHorizontal16Regular />
        </button>
      </div>
    )
  }

  return (
    <section
      className="ai-nav-section ai-nav-history"
      id={panelId}
      role={panelId?'tabpanel':undefined}
      hidden={hidden}
      aria-label={zh ? '历史会话' : 'Session history'}
    >
      <div className="ai-history-toolbar">
        <button
          type="button"
          className="ai-history-new-btn"
          disabled={creating}
          onClick={() => void create()}
        >
          <Add16Regular aria-hidden="true" />
          <span>{zh ? '新建会话' : 'New session'}</span>
        </button>
        <div className="ai-nav-actions">
          {!flattenSingleDefault && visibleGroups.length > 1 && (
            <button
              type="button"
              className="ai-nav-icon"
              aria-label={
                anyExpanded
                  ? zh
                    ? '收起所有项目'
                    : 'Collapse all projects'
                  : zh
                    ? '展开所有项目'
                    : 'Expand all projects'
              }
              title={
                anyExpanded
                  ? zh
                    ? '收起所有项目'
                    : 'Collapse all projects'
                  : zh
                    ? '展开所有项目'
                    : 'Expand all projects'
              }
              onClick={() =>
                setExpanded(
                  visibleGroups.map((g) => projectKey(g.id)),
                  !anyExpanded,
                )
              }
            >
              {anyExpanded ? <ArrowCollapseAll16Regular /> : <ArrowExpandAll16Regular />}
            </button>
          )}
          {onManage && (
            <button
              type="button"
              className="ai-nav-icon"
              aria-label={zh ? '管理会话（项目、归档与回收站）' : 'Manage sessions'}
              title={zh ? '管理会话（项目、归档与回收站）' : 'Manage sessions'}
              onClick={(e) => onManage(e.currentTarget, activeId ?? undefined)}
            >
              <Settings16Regular />
            </button>
          )}
        </div>
      </div>

      <div id={region} className="ai-nav-history-body">
        {(sessions.length > 0 || query) && (
          <label className="ai-nav-search">
            <Search16Regular aria-hidden="true" />
            <input
              type="search"
              aria-label={zh ? '搜索历史会话' : 'Search session history'}
              placeholder={zh ? '搜索会话或项目' : 'Search chats or projects'}
              value={query}
              onChange={(e) => {
                setQuery(e.target.value)
                setMenu(null)
              }}
            />
            {query && (
              <button
                type="button"
                className="ai-nav-search-clear"
                aria-label={zh ? '清空搜索' : 'Clear search'}
                onClick={() => setQuery('')}
              >
                <Dismiss16Regular aria-hidden="true" />
              </button>
            )}
          </label>
        )}

        <div
          className="workspace-chat-session-list"
          onScroll={() => {
            if (menu) setMenu(null)
          }}
          onKeyDown={(e) => {
            if (
              !['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key) ||
              e.altKey ||
              e.ctrlKey ||
              e.metaKey
            )
              return
            const rows = Array.from(
              e.currentTarget.querySelectorAll<HTMLButtonElement>(
                '.ai-nav-group-heading,.workspace-chat-session-main',
              ),
            )
            const i = rows.indexOf(e.target as HTMLButtonElement)
            if (i < 0) return
            e.preventDefault()
            const next =
              e.key === 'Home'
                ? 0
                : e.key === 'End'
                  ? rows.length - 1
                  : Math.max(0, Math.min(rows.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1)))
            rows[next]?.focus()
          }}
        >
          {!visibleGroups.length && (
            <p className="workspace-chat-muted ai-history-empty">
              {filter
                ? zh
                  ? '没有匹配的会话'
                  : 'No matching conversations'
                : zh
                  ? '暂无会话，点击上方“新建会话”开始'
                  : 'No sessions yet'}
            </p>
          )}
          {flattenSingleDefault
            ? visibleGroups[0]!.rows.map(renderSessionRow)
            : visibleGroups.map((g) => {
                const key = projectKey(g.id),
                  expanded = treeOpen(key)
                const folder = g.rows[0]?.meta.folderPath
                return (
                  <div className="ai-nav-group" key={g.id}>
                    <div className="ai-folder-chat-head">
                      <button
                        type="button"
                        className="ai-nav-group-heading"
                        aria-expanded={expanded}
                        title={folder ?? g.name}
                        onClick={() => {
                          setMenu(null)
                          setExpanded([key], !expanded)
                        }}
                        onKeyDown={(e) => {
                          if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
                            e.preventDefault()
                            setExpanded([key], e.key === 'ArrowRight')
                          }
                        }}
                      >
                        <ChevronRight16Regular className="ai-nav-chevron" />
                        {expanded ? <FolderOpen16Regular /> : <Folder16Regular />}
                        <span>{g.name}</span>
                        <small>{g.count}</small>
                      </button>
                      {folder && onStartFolder && (
                        <button
                          type="button"
                          className="ai-nav-icon"
                          title={zh ? '在该文件夹新建会话' : 'New conversation here'}
                          aria-label={zh ? '在该文件夹新建会话' : 'New conversation here'}
                          disabled={creating}
                          onClick={() => onStartFolder(folder)}
                        >
                          <Add16Regular />
                        </button>
                      )}
                    </div>
                    {expanded && g.rows.map(renderSessionRow)}
                  </div>
                )
              })}
        </div>
      </div>

      {visibleMenu &&
        menuSession &&
        createPortal(
          <div
            className="ai-session-menu"
            role="menu"
            aria-label={more}
            ref={menuRef}
            onKeyDown={(e) => {
              const buttons = Array.from(
                e.currentTarget.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'),
              )
              if (e.key === 'Escape') {
                e.preventDefault()
                e.stopPropagation()
                setMenu(null)
                visibleMenu.opener.focus()
              }
              if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
                e.preventDefault()
                const i = buttons.indexOf(document.activeElement as HTMLButtonElement)
                buttons[
                  (i + (e.key === 'ArrowDown' ? 1 : -1) + buttons.length) % buttons.length
                ]?.focus()
              }
              if (e.key === 'Tab') setMenu(null)
            }}
          >
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                const target = menuSession,
                  opener = visibleMenu.opener
                setMenu(null)
                startRename(target, opener)
              }}
            >
              <Edit16Regular />
              {zh ? '重命名' : 'Rename'}
            </button>
            {onManage && (
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  const targetId = menuSession.id,
                    opener = visibleMenu.opener
                  setMenu(null)
                  onManage(opener, targetId)
                }}
              >
                <Settings16Regular />
                {zh ? '归档 / 分类管理' : 'Manage / organize'}
              </button>
            )}
            <button
              type="button"
              role="menuitem"
              className="danger"
              disabled={menuSession.status === 'running'}
              title={
                menuSession.status === 'running'
                  ? zh
                    ? '先停止这个会话'
                    : 'Stop this conversation first'
                  : undefined
              }
              onClick={() => {
                setMenu(null)
                onAction('delete', menuSession, visibleMenu.opener)
              }}
            >
              <Delete16Regular />
              {window.managedSessions
                ? zh
                  ? '移至回收站'
                  : 'Move to recycle bin'
                : zh
                  ? '删除'
                  : 'Delete'}
            </button>
          </div>,
          document.body,
        )}
    </section>
  )
}

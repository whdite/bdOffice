import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import {
  Add16Regular,
  ArrowCollapseAll16Regular,
  ArrowExpandAll16Regular,
  Chat16Regular,
  ChevronRight16Regular,
  Delete16Regular,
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

export function WorkspaceSessionHistory({
  sessions,
  activeId,
  lang,
  busy,
  creating,
  showing,
  onSelect,
  onCreate,
  onAction,
  onManage,
}: {
  sessions: AgentSessionSummary[]
  activeId: string | null
  lang: string
  busy: boolean
  creating: boolean
  showing: boolean
  onSelect(session: AgentSessionSummary): void
  onCreate(): Promise<AgentSessionSummary | undefined>
  onAction(kind: 'rename' | 'delete', session: AgentSessionSummary, opener: HTMLButtonElement): void
  onManage?: ((opener: HTMLButtonElement) => void) | undefined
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
  const visibleMenu =
    showing &&
    menu &&
    open(historySection) &&
    visibleGroups.some(
      (g) => treeOpen(projectKey(g.id)) && g.rows.some((r) => r.meta.id === menu.session.id),
    )
      ? menu
      : null
  const menuSession = visibleMenu
    ? sessions.find((s) => s.id === visibleMenu.session.id)
    : undefined
  useEffect(() => {
    if (menu && !visibleMenu) setMenu(null)
  }, [menu, visibleMenu])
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
    const s = await onCreate()
    if (s) {
      setQuery('')
      setNavigationOpen([historySection, projectKey(groupKey(s))], true)
    }
  }
  const more = zh ? '更多操作' : 'More actions'
  return (
    <section className="ai-nav-section ai-nav-history">
      <div className="workspace-chat-section-head ai-nav-head">
        <button
          type="button"
          className="ai-nav-disclosure"
          aria-label={zh ? '历史会话' : 'Session history'}
          aria-expanded={open(historySection)}
          aria-controls={region}
          onClick={() => {
            setMenu(null)
            setNavigationOpen([historySection], !open(historySection))
          }}
        >
          <ChevronRight16Regular className="ai-nav-chevron" />
          <span>{zh ? '历史会话' : 'History'}</span>
        </button>
        <div className="ai-nav-actions">
          {open(historySection) && visibleGroups.length > 1 && (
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
              aria-label={zh ? '管理会话' : 'Manage sessions'}
              title={zh ? '管理会话' : 'Manage sessions'}
              onClick={(e) => onManage(e.currentTarget)}
            >
              <Settings16Regular />
            </button>
          )}
          <button
            type="button"
            className="ai-nav-icon"
            disabled={creating}
            aria-label={zh ? '新建会话' : 'New session'}
            title={zh ? '新建会话' : 'New session'}
            onClick={() => void create()}
          >
            <Add16Regular />
          </button>
        </div>
      </div>
      <div id={region} hidden={!open(historySection)} className="ai-nav-history-body">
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
            <p className="workspace-chat-muted">
              {filter
                ? zh
                  ? '没有匹配的会话'
                  : 'No matching conversations'
                : zh
                  ? '暂无会话'
                  : 'No sessions yet'}
            </p>
          )}
          {visibleGroups.map((g) => {
            const key = projectKey(g.id),
              expanded = treeOpen(key)
            return (
              <div className="ai-nav-group" key={g.id}>
                <button
                  type="button"
                  className="ai-nav-group-heading"
                  aria-expanded={expanded}
                  title={g.name}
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
                {expanded &&
                  g.rows.map(({ meta: s, depth, hasChildren }) => {
                    const title = workspaceSessionTitle(s.title, lang),
                      key = branchKey(s.id),
                      childOpen = treeOpen(key)
                    return (
                      <div
                        key={s.id}
                        className={
                          'workspace-chat-session ai-nav-session' +
                          (s.id === activeId ? ' active' : '')
                        }
                        style={{ paddingInlineStart: Math.min(depth, 8) * 12 }}
                        onContextMenu={(e) => {
                          e.preventDefault()
                          const opener =
                            e.currentTarget.querySelector<HTMLButtonElement>('.ai-nav-more')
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
                              (childOpen ? (zh ? '收起' : 'Collapse') : zh ? '展开' : 'Expand') +
                              ' ' +
                              title
                            }
                            aria-expanded={childOpen}
                            onClick={() => setExpanded([key], !childOpen)}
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
                          <span className="workspace-chat-session-name">{title}</span>
                          {s.status === 'running' ? (
                            <span className="ai-nav-running">{zh ? '运行中' : 'Running'}</span>
                          ) : s.phase === 'waiting_user' ? (
                            <span className="ai-nav-running">{zh ? '待回复' : 'Reply needed'}</span>
                          ) : s.phase === 'error' || s.phase === 'interrupted' ? (
                            <span className="ai-nav-running agent-session-attention">{zh ? '需要处理' : 'Needs attention'}</span>
                          ) : null}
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
                  })}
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
                setMenu(null)
                onAction('rename', menuSession, visibleMenu.opener)
              }}
            >
              <Edit16Regular />
              {zh ? '重命名' : 'Rename'}
            </button>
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

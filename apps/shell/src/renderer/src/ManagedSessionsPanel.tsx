import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type {
  ManagedProject,
  ManagedSessionMeta,
  ManagedSessionsApi,
  SessionView,
} from '@genoffice/project-store'
import './managed-sessions.css'
import { runLimitsLabel } from './workspace-chat-strings'
import { DogIllustration } from './DogIllustration'
import { SessionMutationDraft, sessionMutationError, type SessionChange } from './session-mutations'
import {
  Add16Regular,
  ChevronRight16Regular,
  Dismiss16Regular,
  Folder16Regular,
  FolderOpen16Regular,
  Search16Regular,
} from '@fluentui/react-icons'
import {
  sessionProjectKey as projectKey,
  sessionBranchKey as parentKey,
  setNavigationOpen,
  useNavigationDisclosure,
  useNavigationSearch,
} from './navigation-disclosure'
import { sessionSubtreeIds, sessionTreeRows } from './session-tree'

declare global {
  interface Window {
    managedSessions?: ManagedSessionsApi
  }
}

export { sessionTreeRows } from './session-tree'

function formatUpdatedDate(iso: string, zh: boolean): string {
  const ms = Date.parse(iso)
  if (!Number.isFinite(ms)) return ''
  const diffMin = Math.max(0, Math.floor((Date.now() - ms) / 60000))
  if (diffMin < 1) return zh ? '刚刚' : 'Just now'
  if (diffMin < 60) return zh ? `${diffMin}分钟前` : `${diffMin}m ago`
  const diffHr = Math.floor(diffMin / 60)
  if (diffHr < 24) return zh ? `${diffHr}小时前` : `${diffHr}h ago`
  const diffDay = Math.floor(diffHr / 24)
  if (diffDay === 1) return zh ? '昨天' : 'Yesterday'
  return new Date(ms).toLocaleDateString()
}

export function ManagedSessionsPanel({
  lang,
  onClose,
  onResume,
  onFolder,
  onLoadMemory,
  onSwitchToMemory,
  currentSessionId,
  initialSessionId,
}: {
  lang: string
  onClose(): void
  onResume(id: string): Promise<void>
  onFolder(): void
  onLoadMemory?(id: string): Promise<void>
  onSwitchToMemory?(): void
  currentSessionId?: string | null
  initialSessionId?: string | null
}) {
  const api = window.managedSessions!
  const zh = /^zh/i.test(lang),
    label = (cn: string, en: string) => (zh ? cn : en)
  const [projects, setProjects] = useState<ManagedProject[]>([])
  const [sessions, setSessions] = useState<ManagedSessionMeta[]>([])
  const [loaded, setLoaded] = useState(false)
  const [project, setProject] = useState('')
  const [state, setState] = useState<'active' | 'archived' | 'trashed'>('active')
  const disclosure = useNavigationDisclosure()
  const {
    query,
    filter,
    setQuery,
    expanded: treeOpen,
    setExpanded,
  } = useNavigationSearch(disclosure)
  const [selected, setSelected] = useState<string | null>(
    initialSessionId ?? currentSessionId ?? null,
  )
  const [view, setView] = useState<SessionView | null>(null)
  const [name, setName] = useState(''),
    [markdown, setMarkdown] = useState('')
  const [targetProject, setTargetProject] = useState('default'),
    [parent, setParent] = useState('')
  const [projectName, setProjectName] = useState('')
  const [busy, setBusy] = useState(false),
    [error, setError] = useState(''),
    [notice, setNotice] = useState('')
  const request = useRef(0),
    detailRequest = useRef(0)
  const mutation = useRef(new SessionMutationDraft()),
    lock = useRef(false)
  const cancelRefresh = useCallback(() => {
    request.current++
  }, [])
  const refresh = useCallback(async () => {
    const seq = ++request.current
    const [p, s] = await Promise.all([api.projects(), api.list({ state: 'all' })])
    if (seq === request.current) {
      setProjects(p)
      setSessions(s)
      setLoaded(true)
    }
  }, [api])
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined
    void refresh().catch((e) => setError(String(e)))
    const off = api.onChanged(() => {
      clearTimeout(timer)
      timer = setTimeout(() => void refresh().catch((e) => setError(String(e))), 150)
    })
    return () => {
      off()
      clearTimeout(timer)
      cancelRefresh()
    }
  }, [api, refresh, cancelRefresh])

  const projectScoped = useMemo(
    () => sessions.filter((s) => !project || s.projectId === project),
    [sessions, project],
  )
  const stateCounts = useMemo(
    () => ({
      active: projectScoped.filter((s) => s.state === 'active').length,
      archived: projectScoped.filter((s) => s.state === 'archived').length,
      trashed: projectScoped.filter((s) => s.state === 'trashed').length,
    }),
    [projectScoped],
  )

  const visible = useMemo(
    () => projectScoped.filter((s) => s.state === state),
    [projectScoped, state],
  )
  const currentProject = projects.find((p) => p.id === project)
  const projectLabel = useCallback(
    (p: ManagedProject) =>
      p.id === 'default' && p.name === 'Unassigned' ? label('未分类', 'Unassigned') : p.name,
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [zh],
  )

  const groups = useMemo(() => {
    const grouped = new Map<string, ManagedSessionMeta[]>()
    for (const s of visible) {
      const group = grouped.get(s.projectId) ?? []
      group.push(s)
      grouped.set(s.projectId, group)
    }
    return projects
      .filter((p) => !project || p.id === project)
      .map((p) => {
        const members = grouped.get(p.id) ?? []
        const projectMatches = projectLabel(p).toLocaleLowerCase().includes(filter)
        const matches = (s: ManagedSessionMeta) =>
          projectMatches || (s.title + ' ' + s.summaryPreview).toLocaleLowerCase().includes(filter)
        const rows = sessionTreeRows(
          members,
          (id) => treeOpen(parentKey(id)),
          filter ? matches : undefined,
        )
        return { project: p, rows, count: filter ? members.filter(matches).length : members.length }
      })
      .filter((g) => g.rows.length)
  }, [visible, projects, project, filter, projectLabel, treeOpen])

  // Keep detail selection aligned with the active filter so switching tabs never leaves a stale blank pane.
  useEffect(() => {
    if (!loaded) return
    if (!groups.length) {
      if (selected !== null) setSelected(null)
      return
    }
    const visibleIds = new Set(groups.flatMap((g) => g.rows.map((r) => r.meta.id)))
    const existsInState = !filter && visible.some((s) => s.id === selected)
    if (!selected || (!visibleIds.has(selected) && !existsInState)) {
      setSelected(groups[0]!.rows[0]!.meta.id)
    }
  }, [loaded, groups, selected, visible, filter])

  useEffect(() => {
    const seq = ++detailRequest.current
    setView(null)
    if (!selected) return
    void api
      .get(selected)
      .then((v) => {
        if (seq !== detailRequest.current) return
        setView(v)
        setName(v.session.meta.title)
        setMarkdown(v.markdown)
        setTargetProject(v.session.meta.projectId)
        setParent(v.session.meta.parentId ?? '')
      })
      .catch((e) => {
        if (seq === detailRequest.current) setError(String(e))
      })
  }, [selected, api])

  const run = async (action: () => Promise<unknown>) => {
    if (lock.current) return
    lock.current = true
    setBusy(true)
    setError('')
    setNotice('')
    try {
      await action()
      await refresh()
    } catch (e) {
      setError(sessionMutationError(e, zh))
    } finally {
      lock.current = false
      setBusy(false)
    }
  }
  const changeSession = async (change: SessionChange) => {
    if (!view) return
    const current = view
    const version = await mutation.current.apply(api, current, change)
    if (version)
      setView((previous) =>
        previous?.session.meta.id === current.session.meta.id ? { ...previous, version } : previous,
      )
  }

  const meta = visible.find((s) => s.id === selected)
  const active = meta?.state === 'active',
    running = meta?.phase === 'running'
  const subtree = useMemo(() => sessionSubtreeIds(sessions, selected), [sessions, selected])
  const validParent = (s: ManagedSessionMeta) =>
    s.projectId === targetProject && s.state === 'active' && !subtree.has(s.id)
  const create = async (parentId?: string) => {
    const m = await api.create(parentId ? meta?.projectId : project || 'default', parentId)
    setState('active')
    setSelected(m.id)
    setQuery('')
    const parents = [projectKey(m.projectId)]
    const byId = new Map(sessions.map((s) => [s.id, s]))
    for (let id = parentId; id && !parents.includes(parentKey(id)); id = byId.get(id)?.parentId)
      parents.push(parentKey(id))
    setNavigationOpen(parents, true)
    if (parentId) setProject(m.projectId)
  }
  const resumeById = async (sessionId: string) => {
    const result = await api.resume(sessionId)
    if (result.cancelled) return
    if (result.sessionId) await onResume(result.sessionId)
    onClose()
  }
  const resume = async () => {
    if (!selected) return
    await resumeById(selected)
  }

  const nameChanged = !!meta && !!name.trim() && name.trim() !== meta.title
  const classifyChanged =
    !!meta && (targetProject !== meta.projectId || parent !== (meta.parentId ?? ''))
  const markdownChanged = !!view && markdown !== view.markdown

  return (
    <section
      className="managed-sessions"
      role="region"
      aria-label={label('会话管理', 'Session management')}
      onKeyDown={(e) => {
        if (e.key === 'Escape' && !busy && !e.nativeEvent.isComposing) {
          e.stopPropagation()
          const details = (e.target as HTMLElement).closest('details[open]')
          if (details) {
            ;(details as HTMLDetailsElement).open = false
            details.querySelector('summary')?.focus()
          } else onClose()
        }
      }}
    >
      <header className="managed-panel-head">
        <div className="managed-panel-head-left">
          <strong>{label('记忆与会话中心', 'Memory & sessions')}</strong>
          <div className="managed-panel-tabs" role="tablist" aria-label={label('管理视图', 'Management views')}>
            {onSwitchToMemory && (
              <button
                type="button"
                role="tab"
                aria-selected="false"
                disabled={busy}
                onClick={onSwitchToMemory}
              >
                {label('记忆总览', 'Memory overview')}
              </button>
            )}
            <button type="button" role="tab" aria-selected="true" className="active">
              {label('会话与项目', 'Sessions & projects')}
            </button>
          </div>
        </div>
        <button
          type="button"
          className="managed-panel-close"
          onClick={onClose}
          aria-label={label('关闭管理', 'Close manager')}
        >
          <Dismiss16Regular aria-hidden="true" />
        </button>
      </header>

      <div className="managed-session-bar">
        <div className="managed-state-tabs" role="tablist" aria-label={label('会话状态', 'Session state')}>
          {(
            [
              ['active', label('活跃', 'Active'), stateCounts.active],
              ['archived', label('已归档', 'Archived'), stateCounts.archived],
              ['trashed', label('回收站', 'Recycle bin'), stateCounts.trashed],
            ] as const
          ).map(([key, text, count]) => (
            <button
              key={key}
              type="button"
              role="tab"
              aria-selected={state === key}
              className={state === key ? 'active' : ''}
              onClick={() => setState(key)}
            >
              <span>{text}</span>
              <small>{count}</small>
            </button>
          ))}
        </div>

        <div className="managed-bar-controls">
          <label className="managed-search-box">
            <Search16Regular aria-hidden="true" />
            <input
              type="search"
              aria-label={label('搜索会话', 'Search sessions')}
              placeholder={label('搜索名称或摘要', 'Search name or summary')}
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
            {query && (
              <button
                type="button"
                className="managed-search-clear"
                aria-label={label('清空搜索', 'Clear search')}
                onClick={() => setQuery('')}
              >
                <Dismiss16Regular aria-hidden="true" />
              </button>
            )}
          </label>
          <select
            aria-label={label('项目筛选', 'Project filter')}
            value={project}
            onChange={(e) => {
              setProject(e.target.value)
              setProjectName('')
            }}
          >
            <option value="">{label('所有项目', 'All projects')}</option>
            {projects.map((p) => (
              <option key={p.id} value={p.id}>
                {projectLabel(p)}
              </option>
            ))}
          </select>
          <button
            type="button"
            className="managed-primary"
            disabled={busy}
            onClick={() => void run(() => create())}
          >
            <Add16Regular aria-hidden="true" />
            <span>{label('新建会话', 'New session')}</span>
          </button>
          <button
            type="button"
            disabled={busy}
            onClick={() =>
              void run(async () => {
                const m = await api.importSession()
                if (m) {
                  setSelected(m.id)
                  setProject('')
                  setState('active')
                }
              })
            }
          >
            {label('导入', 'Import')}
          </button>
        </div>

        <details className="managed-project-options">
          <summary>
            <span>{label('项目与工作区文件夹管理', 'Projects & workspace folder')}</span>
            {currentProject && (
              <small>
                {projectLabel(currentProject)} ·{' '}
                {currentProject.folder ?? label('应用自动管理', 'Managed by app')}
              </small>
            )}
          </summary>
          <div className="managed-project-controls">
            <input
              aria-label={label('项目名称', 'Project name')}
              placeholder={label('输入项目名称…', 'Project name…')}
              maxLength={160}
              value={projectName}
              onChange={(e) => setProjectName(e.target.value)}
            />
            <button
              type="button"
              disabled={busy || !projectName.trim()}
              onClick={() =>
                void run(async () => {
                  const p = await api.createProject(projectName)
                  setProject(p.id)
                  setProjectName('')
                })
              }
            >
              {label('新建项目', 'New project')}
            </button>
            {project && (
              <button
                type="button"
                disabled={busy || !projectName.trim()}
                onClick={() => void run(() => api.renameProject(project, projectName))}
              >
                {label('项目改名', 'Rename project')}
              </button>
            )}
            {project && (
              <button
                type="button"
                disabled={busy}
                title={currentProject?.folder}
                onClick={() => void run(() => api.bindProjectFolder(project))}
              >
                {label('关联文件夹', 'Connect folder')}
              </button>
            )}
            <button type="button" disabled={busy} onClick={onFolder}>
              {label('切换工作区文件夹', 'Switch folder workspace')}
            </button>
          </div>
        </details>
      </div>

      {error && (
        <p role="alert" className="managed-session-error">
          {error}
        </p>
      )}
      {notice && (
        <p role="status" className="managed-session-notice">
          {notice}
        </p>
      )}

      <div className="managed-session-body" aria-busy={busy}>
        <nav aria-label={label('会话列表', 'Sessions')}>
          {!groups.length && (
            <div className="managed-session-empty">
              {!error && (
                <div className="managed-session-empty-illustration">
                  <DogIllustration scene="memory" />
                </div>
              )}
              <p>
                {query
                  ? label(
                      '没有匹配的会话，试试其他关键词。',
                      'No matching conversations. Try another search.',
                    )
                  : state === 'archived'
                    ? label('暂无已归档会话。', 'No archived sessions.')
                    : state === 'trashed'
                      ? label('回收站为空。', 'Recycle bin is empty.')
                      : label('此处还没有会话。', 'No sessions here yet.')}
              </p>
            </div>
          )}
          {groups.map((g) => {
            const key = projectKey(g.project.id),
              open = treeOpen(key)
            return (
              <div key={g.project.id} className="managed-tree-group">
                <button
                  type="button"
                  className="ai-nav-group-heading"
                  aria-expanded={open}
                  onClick={() => setExpanded([key], !open)}
                  onKeyDown={(e) => {
                    if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
                      e.preventDefault()
                      setExpanded([key], e.key === 'ArrowRight')
                    }
                  }}
                >
                  <ChevronRight16Regular className="ai-nav-chevron" />
                  {open ? <FolderOpen16Regular /> : <Folder16Regular />}
                  <span>{projectLabel(g.project)}</span>
                  <small>{g.count}</small>
                </button>
                {open &&
                  g.rows.map(({ meta: m, depth, hasChildren }) => {
                    const k = parentKey(m.id),
                      expanded = treeOpen(k)
                    return (
                      <div
                        key={m.id}
                        className="managed-tree-row"
                        style={{ paddingInlineStart: Math.min(depth, 8) * 12 }}
                      >
                        {hasChildren ? (
                          <button
                            type="button"
                            className="ai-nav-branch"
                            aria-expanded={expanded}
                            aria-label={
                              (expanded ? label('收起', 'Collapse') : label('展开', 'Expand')) +
                              ' ' +
                              m.title
                            }
                            onClick={() => setExpanded([k], !expanded)}
                          >
                            <ChevronRight16Regular className="ai-nav-chevron" />
                          </button>
                        ) : (
                          <span className="managed-branch-spacer" />
                        )}
                        <button
                          type="button"
                          className={'managed-session-item' + (selected === m.id ? ' selected' : '')}
                          aria-current={selected === m.id ? 'true' : undefined}
                          onClick={() => setSelected(m.id)}
                          onDoubleClick={() => {
                            if (m.state === 'active' && !busy) void run(() => resumeById(m.id))
                          }}
                          title={m.title}
                        >
                          <span className="managed-session-item-head">
                            <strong>{m.title}</strong>
                            {m.id === currentSessionId && (
                              <span className="managed-pill current">{label('当前', 'Current')}</span>
                            )}
                          </span>
                          <small>
                            {m.kind === 'file'
                              ? label('文件 AI', 'File AI')
                              : label('AI 大狗', 'AI BigDog')}{' '}
                            ·{' '}
                            {m.phase === 'running'
                              ? label('运行中', 'Running')
                              : formatUpdatedDate(m.updatedAt, zh)}
                          </small>
                        </button>
                      </div>
                    )
                  })}
              </div>
            )
          })}
        </nav>

        <div className="managed-session-detail">
          {!view || !meta || view.session.meta.id !== meta.id ? (
            <div className="managed-detail-placeholder">
              <p>
                {label(
                  '从左侧选择一条会话，可继续对话、整理项目归属或编辑记忆摘要。',
                  'Select a session on the left to continue chatting, organize projects, or edit its memory summary.',
                )}
              </p>
            </div>
          ) : (
            <>
              <section className="managed-detail-card managed-detail-hero">
                <div className="managed-detail-hero-head">
                  <h3>{meta.title}</h3>
                  <div className="managed-detail-badges">
                    <span className="managed-pill">
                      {meta.kind === 'file'
                        ? label('文件 AI', 'File AI')
                        : label('AI 大狗', 'AI BigDog')}
                    </span>
                    <span
                      className={
                        'managed-pill ' +
                        (running ? 'running' : meta.state === 'trashed' ? 'trashed' : meta.state)
                      }
                    >
                      {running
                        ? label('运行中', 'Running')
                        : meta.state === 'archived'
                          ? label('已归档', 'Archived')
                          : meta.state === 'trashed'
                            ? label('回收站', 'Recycle bin')
                            : label('活跃', 'Active')}
                    </span>
                    <small>{formatUpdatedDate(meta.updatedAt, zh)}</small>
                  </div>
                </div>
                {meta.source?.filePath && (
                  <small className="managed-source-path" title={meta.source.filePath}>
                    {meta.source.filePath}
                  </small>
                )}
                <div className="managed-session-actions">
                  {active && (
                    <button
                      type="button"
                      className="managed-primary"
                      disabled={busy}
                      onClick={() => void run(resume)}
                    >
                      {label('继续会话', 'Continue session')}
                    </button>
                  )}
                  {meta.state === 'archived' && (
                    <button
                      type="button"
                      className="managed-primary"
                      disabled={busy || running}
                      onClick={() =>
                        void run(() => changeSession({ kind: 'archive', archived: false }))
                      }
                    >
                      {label('取消归档', 'Unarchive')}
                    </button>
                  )}
                  {meta.state === 'trashed' && (
                    <button
                      type="button"
                      className="managed-primary"
                      disabled={busy}
                      onClick={() => void run(() => changeSession({ kind: 'restore' }))}
                    >
                      {label('恢复会话', 'Restore')}
                    </button>
                  )}
                  {active && onLoadMemory && meta.id !== currentSessionId && (
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() =>
                        void run(async () => {
                          await onLoadMemory(meta.id)
                          onClose()
                        })
                      }
                    >
                      {label('加载记忆到当前对话', 'Load memory into current chat')}
                    </button>
                  )}
                  {running && (
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => void run(() => api.cancel(meta.id))}
                    >
                      {label('停止运行', 'Stop run')}
                    </button>
                  )}
                  {active && (
                    <button
                      type="button"
                      disabled={busy || running}
                      onClick={() => void run(() => create(meta.id))}
                    >
                      {label('新建子会话', 'New child session')}
                    </button>
                  )}
                  {meta.state === 'trashed' ? (
                    <button
                      type="button"
                      className="danger"
                      disabled={busy}
                      onClick={() =>
                        void run(async () => {
                          if (await api.destroy(meta.id)) {
                            setSelected(null)
                            setView(null)
                          }
                        })
                      }
                    >
                      {label('永久销毁…', 'Destroy permanently…')}
                    </button>
                  ) : (
                    <details className="managed-session-more" key={meta.id + meta.state}>
                      <summary>{label('更多操作', 'More actions')}</summary>
                      <div className="managed-secondary-actions">
                        {active && (
                          <button
                            type="button"
                            disabled={busy || running}
                            onClick={() =>
                              void run(() => changeSession({ kind: 'archive', archived: true }))
                            }
                          >
                            {label('归档', 'Archive')}
                          </button>
                        )}
                        <button
                          type="button"
                          disabled={busy || running}
                          onClick={() =>
                            void run(async () => {
                              const path = await api.exportSession(meta.id)
                              if (path) setNotice(label('已导出：', 'Exported: ') + path)
                            })
                          }
                        >
                          {label('导出 MD + JSON', 'Export MD + JSON')}
                        </button>
                        <button
                          type="button"
                          className="danger"
                          disabled={busy || running}
                          onClick={() => void run(() => changeSession({ kind: 'trash' }))}
                        >
                          {label('移至回收站', 'Move to recycle bin')}
                        </button>
                      </div>
                    </details>
                  )}
                </div>
              </section>

              <section className="managed-detail-card">
                <h4 className="managed-card-title">{label('基本信息与项目分类', 'Details & organization')}</h4>
                <form
                  className="managed-inline-field"
                  onSubmit={(e) => {
                    e.preventDefault()
                    if (!busy && nameChanged && meta.state !== 'trashed')
                      void run(() => changeSession({ kind: 'rename', title: name }))
                  }}
                >
                  <label>
                    {label('会话名称', 'Session name')}
                    <input
                      value={name}
                      maxLength={160}
                      disabled={meta.state === 'trashed'}
                      onChange={(e) => setName(e.target.value)}
                    />
                  </label>
                  <button
                    type="submit"
                    disabled={busy || !nameChanged || meta.state === 'trashed'}
                  >
                    {label('保存名称', 'Save name')}
                  </button>
                </form>

                <div className="managed-session-classify">
                  <label>
                    {label('所属项目', 'Project')}
                    <select
                      value={targetProject}
                      disabled={meta.state === 'trashed'}
                      onChange={(e) => {
                        setTargetProject(e.target.value)
                        setParent('')
                      }}
                    >
                      {projects.map((p) => (
                        <option key={p.id} value={p.id}>
                          {projectLabel(p)}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    {label('上级会话', 'Parent session')}
                    <select
                      value={parent}
                      disabled={meta.state === 'trashed'}
                      onChange={(e) => setParent(e.target.value)}
                    >
                      <option value="">{label('顶层会话', 'Top level')}</option>
                      {sessions.filter(validParent).map((s) => (
                        <option key={s.id} value={s.id}>
                          {s.title}
                        </option>
                      ))}
                    </select>
                  </label>
                  <button
                    type="button"
                    disabled={busy || running || meta.state === 'trashed' || !classifyChanged}
                    onClick={() =>
                      void run(() =>
                        changeSession({
                          kind: 'move',
                          projectId: targetProject,
                          parentId: parent || null,
                        }),
                      )
                    }
                  >
                    {label('保存分类', 'Save classification')}
                  </button>
                </div>
              </section>

              <section className="managed-detail-card managed-detail-memory-card">
                <div className="managed-card-head">
                  <h4 className="managed-card-title">
                    {label('记忆摘要（Markdown）', 'Memory summary (Markdown)')}
                    {markdownChanged && (
                      <small className="managed-dirty-badge">{label('未保存', 'Unsaved')}</small>
                    )}
                  </h4>
                  <button
                    type="button"
                    className={markdownChanged ? 'managed-primary' : ''}
                    disabled={busy || meta.state === 'trashed' || !markdownChanged}
                    onClick={() =>
                      void run(async () => {
                        await changeSession({ kind: 'update_memory', markdown })
                        setNotice(
                          label(
                            '摘要已保存，后续对话不会覆盖手动摘要。',
                            'Summary saved. Future turns will preserve your manual summary.',
                          ),
                        )
                      })
                    }
                  >
                    {label('保存摘要', 'Save summary')}
                  </button>
                </div>
                <textarea
                  aria-label={label('记忆摘要（Markdown）', 'Memory summary (Markdown)')}
                  spellCheck={false}
                  value={markdown}
                  disabled={meta.state === 'trashed'}
                  onChange={(e) => setMarkdown(e.target.value)}
                />
              </section>

              <details className="managed-session-budget">
                <summary>{label('运行预算与恢复说明', 'Run budget & recovery details')}</summary>
                <small>
                  {label('运行预算', 'Run budget')}: {runLimitsLabel(view.session.context.budget, zh)}{' '}
                  · {view.session.context.budget.maxHistory} {label('条上下文', 'context messages')}
                  <br />
                  {label(
                    '恢复对话上下文；可在任务记录中继续符合条件的中断任务，执行前会重新检查。',
                    'Restores conversation context. Eligible interrupted tasks can continue from task history after revalidation.',
                  )}
                </small>
              </details>
            </>
          )}
        </div>
      </div>
    </section>
  )
}

import { useEffect, useId, useMemo, useState } from 'react'
import { useWorkspaceFileActions } from './WorkspaceFileActions'
import type { BrowserFileResult } from '../../shared/workspace-agent-api'
import {
  Add16Regular,
  ArrowClockwise16Regular,
  ChevronRight16Regular,
  Clock16Regular,
  Dismiss16Regular,
  Folder16Regular,
  FolderOpen16Regular,
  MoreHorizontal16Regular,
  ChevronDoubleUp16Regular,
  Search16Regular,
} from '@fluentui/react-icons'
import {
  fileCapability,
  fileCapabilityLabel,
  fileExtension,
} from '@genoffice/file-parse/file-types'
import type { RecentEntry } from '../../shared/home-api'
import type {
  WorkspaceDescriptor,
  WorkspaceFileEntry,
  WorkspaceFileType,
} from '../../shared/workspace-agent-api'
import { navigationKey, setNavigationOpen, useNavigationDisclosure } from './navigation-disclosure'
import {
  referencePathKey,
  relativeWorkspacePath,
  type ChatReferenceFile,
} from './workspace-chat-files'

export type FileFilterCategory = 'all' | 'doc' | 'sheet' | 'slide' | 'pdf' | 'other'

export interface WorkspaceFileTreeNode {
  path: string
  name: string
  directory: boolean
  entry?: WorkspaceFileEntry
  children: WorkspaceFileTreeNode[]
  lazy?: boolean
}

const FILE_ICON: Record<string, string> = {
  docx: 'DOC',
  pptx: 'PPT',
  xlsx: 'XLS',
  xlsm: 'XLS',
  pdf: 'PDF',
  md: 'MD',
  txt: 'TXT',
  csv: 'CSV',
  json: 'JSON',
}

function fileNameFromPath(path: string): string {
  return path.split(/[\\/]/).pop() ?? path
}

export function workspaceFileLabel(entry: ChatReferenceFile): string {
  if (entry.type === 'unknown' || entry.type === 'text') {
    const extension = fileExtension(entry.name || fileNameFromPath(entry.path))
    return extension && /^[a-z0-9]{1,4}$/i.test(extension) ? extension.toUpperCase() : 'FILE'
  }
  return FILE_ICON[entry.type] ?? entry.type.toUpperCase()
}

export function fileCategoryOf(
  nameOrPath: string,
  type?: string,
): Exclude<FileFilterCategory, 'all'> {
  const ext = (fileExtension(nameOrPath) || type || '').toLowerCase()
  if (['docx', 'doc', 'md', 'txt', 'rtf', 'odt', 'html', 'htm', 'hwp'].includes(ext)) return 'doc'
  if (['xlsx', 'xlsm', 'xls', 'csv', 'ods'].includes(ext)) return 'sheet'
  if (['pptx', 'ppt', 'odp'].includes(ext)) return 'slide'
  if (ext === 'pdf') return 'pdf'
  return 'other'
}

export function buildWorkspaceFileTree(entries: WorkspaceFileEntry[]): WorkspaceFileTreeNode[] {
  const root: WorkspaceFileTreeNode = { path: '', name: '', directory: true, children: [] }
  const byPath = new Map<string, WorkspaceFileTreeNode>([['', root]])
  const ensureDirectory = (path: string): WorkspaceFileTreeNode => {
    const normalized = path.replace(/\\/g, '/').replace(/^\.\//, '').replace(/\/$/, '')
    if (!normalized) return root
    const existing = byPath.get(normalized)
    if (existing) return existing
    const parentPath = normalized.slice(0, Math.max(0, normalized.lastIndexOf('/')))
    const parent = ensureDirectory(parentPath)
    const node: WorkspaceFileTreeNode = {
      path: normalized,
      name: fileNameFromPath(normalized),
      directory: true,
      children: [],
    }
    parent.children.push(node)
    byPath.set(normalized, node)
    return node
  }
  for (const entry of entries) {
    const path = entry.path.replace(/\\/g, '/')
    const parentPath = path.slice(0, Math.max(0, path.lastIndexOf('/')))
    const parent = entry.directory ? ensureDirectory(path) : ensureDirectory(parentPath)
    if (entry.directory) {
      const node = byPath.get(path) ?? parent
      node.entry = entry
      continue
    }
    const node: WorkspaceFileTreeNode = {
      path,
      name: entry.name || fileNameFromPath(path),
      directory: false,
      entry,
      children: [],
    }
    parent.children.push(node)
    byPath.set(path, node)
  }
  const sort = (nodes: WorkspaceFileTreeNode[]) => {
    nodes.sort((a, b) => {
      if (a.directory !== b.directory) return a.directory ? -1 : 1
      return a.name.localeCompare(b.name, undefined, { sensitivity: 'base' })
    })
    nodes.forEach((node) => sort(node.children))
  }
  sort(root.children)
  return root.children
}

function filterTree(
  nodes: WorkspaceFileTreeNode[],
  matches: (entry: WorkspaceFileEntry) => boolean,
): WorkspaceFileTreeNode[] {
  const out: WorkspaceFileTreeNode[] = []
  for (const node of nodes) {
    if (node.directory) {
      const children = filterTree(node.children, matches)
      if (children.length > 0 || (node.entry && matches(node.entry))) {
        out.push({ ...node, children })
      }
      continue
    }
    if (node.entry && matches(node.entry)) out.push(node)
  }
  return out
}

function formatRecentTime(mtimeMs: number, zh: boolean): string {
  if (!Number.isFinite(mtimeMs) || mtimeMs <= 0) return ''
  const diffMin = Math.max(0, Math.floor((Date.now() - mtimeMs) / 60000))
  if (diffMin < 1) return zh ? '刚刚' : 'Just now'
  if (diffMin < 60) return zh ? `${diffMin}分钟前` : `${diffMin}m ago`
  const diffHr = Math.floor(diffMin / 60)
  if (diffHr < 24) return zh ? `${diffHr}小时前` : `${diffHr}h ago`
  const diffDay = Math.floor(diffHr / 24)
  if (diffDay === 1) return zh ? '昨天' : 'Yesterday'
  if (diffDay < 7) return zh ? `${diffDay}天前` : `${diffDay}d ago`
  const d = new Date(mtimeMs)
  return `${d.getMonth() + 1}/${d.getDate()}`
}

function recentEntryToType(ext: string): WorkspaceFileType {
  return fileCapability(`file.${ext.replace(/^\./, '')}`).kind
}

function FileTreeBranch({
  actions,
  node,
  workspaceId,
  generation,
  disclosure,
  zh,
  filtering,
  busy,
  listDirectory,
  onOpen,
  onAttach,
  depth = 0,
}: {
  actions: ReturnType<typeof useWorkspaceFileActions>
  node: WorkspaceFileTreeNode
  workspaceId: string
  generation: number
  disclosure: ReturnType<typeof useNavigationDisclosure>
  zh: boolean
  filtering: boolean
  busy: boolean
  listDirectory(path: string): Promise<WorkspaceFileEntry[]>
  onOpen(path: string): void
  onAttach(path: string): void
  depth?: number
}) {
  const branch = navigationKey('workspace-dir', workspaceId, referencePathKey(node.path))
  const open = filtering || disclosure(branch, !node.lazy && depth === 0)
  const id = useId()
  const [result, setResult] = useState<{
    branch: string
    generation: number
    entries?: WorkspaceFileEntry[]
    error?: string
  } | null>(null)
  const cached = result?.branch === branch && result.generation === generation ? result : null
  useEffect(() => {
    if (!node.lazy || !open || cached) return
    let alive = true
    listDirectory(node.path)
      .then((entries) => {
        if (alive) setResult({ branch, generation, entries })
      })
      .catch((error) => {
        if (alive) setResult({ branch, generation, error: String(error) })
      })
    return () => {
      alive = false
    }
  }, [branch, generation, node.lazy, node.path, open, cached, listDirectory])

  if (node.directory) {
    const children = node.lazy
      ? (cached?.entries ?? []).map((entry): WorkspaceFileTreeNode => ({
          path: entry.path,
          name: entry.name,
          directory: entry.directory,
          entry,
          children: [],
          lazy: entry.directory,
        }))
      : node.children
    return (
      <details className="workspace-chat-tree-dir" open={open}>
        <summary
          {...actions.row(
            { path: node.path, directory: true, linked: depth === 0 && !!node.lazy },
            branch,
          )}
          title={node.path}
          aria-expanded={open}
          aria-controls={id}
          style={{ paddingInlineStart: 8 + depth * 12 }}
          onClick={(e) => {
            e.preventDefault()
            setNavigationOpen([branch], !open)
          }}
          onKeyDown={(e) => {
            if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
              e.preventDefault()
              setNavigationOpen([branch], e.key === 'ArrowRight')
            }
          }}
        >
          <ChevronRight16Regular className="ai-nav-chevron" aria-hidden="true" />
          {open ? (
            <FolderOpen16Regular aria-hidden="true" />
          ) : (
            <Folder16Regular aria-hidden="true" />
          )}
          <span className="workspace-chat-tree-dir-name">{node.name}</span>
        </summary>
        <div
          id={id}
          className="workspace-chat-tree-children"
          style={{ '--branch-left': 15 + depth * 12 + 'px' } as React.CSSProperties}
        >
          {open && (
            <>
              {cached?.error ? (
                <div className="workspace-chat-muted" role="alert">
                  {cached.error}{' '}
                  <button type="button" onClick={() => setResult(null)}>
                    {zh ? '重试' : 'Retry'}
                  </button>
                </div>
              ) : node.lazy && !cached ? (
                <small className="workspace-chat-muted">{zh ? '正在读取…' : 'Loading…'}</small>
              ) : !children.length ? (
                <small className="workspace-chat-muted ai-nav-empty-folder">
                  {zh ? '空文件夹' : 'Empty folder'}
                </small>
              ) : null}
              {children.map((child) => (
                <FileTreeBranch
                  actions={actions}
                  key={child.path}
                  node={child}
                  workspaceId={workspaceId}
                  generation={generation}
                  disclosure={disclosure}
                  zh={zh}
                  filtering={filtering}
                  busy={busy}
                  listDirectory={listDirectory}
                  onOpen={onOpen}
                  onAttach={onAttach}
                  depth={depth + 1}
                />
              ))}
            </>
          )}
        </div>
      </details>
    )
  }

  const entry = node.entry
  if (!entry) return null
  const displayName = entry.name || fileNameFromPath(entry.path)
  const cap = fileCapability(displayName)
  return (
    <div
      className="workspace-chat-file-row"
      {...actions.row({
        path: entry.path,
        directory: false,
        linked: !!entry.registered && depth === 0 && /^(?:[a-z]:[\\/]|\/|\\\\)/i.test(entry.path),
      })}
      style={{ paddingInlineStart: 4 + depth * 12 }}
    >
      <button
        type="button"
        className="workspace-chat-file"
        onClick={() => onOpen(entry.path)}
        title={entry.path}
        aria-description={fileCapabilityLabel(cap, zh)}
        data-file-read={cap.read}
        data-file-open={cap.open}
      >
        <span className={`workspace-chat-file-type ${entry.type}`}>
          {workspaceFileLabel(entry)}
        </span>
        <span className="workspace-chat-file-name">{displayName}</span>
        {cap.edit === 'none' && (
          <small className="file-capability-tag">
            {cap.preview === 'metadata'
              ? zh
                ? '仅信息'
                : 'Info'
              : cap.preview === 'image'
                ? zh
                  ? '图像'
                  : 'Image'
                : zh
                  ? '只读'
                  : 'Read-only'}
          </small>
        )}
      </button>
        <button
        type="button"
        className="ai-nav-icon ai-file-row-action"
        disabled={busy}
        title={zh ? '引用到当前对话' : 'Reference in chat'}
        aria-label={zh ? `引用 ${displayName}` : `Reference ${displayName}`}
        onClick={() => onAttach(entry.path)}
      >
        <Add16Regular aria-hidden="true" />
      </button>
    </div>
  )
}

export interface WorkspaceFilesPanelProps {
  panelId?: string
  workspace: WorkspaceDescriptor
  referenceFiles: ChatReferenceFile[]
  localFiles: WorkspaceFileEntry[]
  externalFiles: WorkspaceFileEntry[]
  recentFiles: RecentEntry[]
  lang: string
  busy: boolean
  hidden?: boolean
  refreshGeneration: number
  noFilesLabel: string
  refreshLabel: string
  listDirectory(path: string): Promise<WorkspaceFileEntry[]>
  onOpenFile(path: string): void
  onAttachPath(path: string): void
  onInsertMention(file: ChatReferenceFile): void
  onRemoveReference(path: string): void
  onAddFiles(): void
  onChangeWorkspace(): void
  onRefresh(): void
  onStartFolder(paths: string[]): void
  onFileChanged(result: BrowserFileResult): Promise<void>
}

export function WorkspaceFilesPanel({
  panelId,
  workspace,
  referenceFiles,
  localFiles,
  externalFiles,
  recentFiles,
  lang,
  busy,
  hidden = false,
  refreshGeneration,
  noFilesLabel,
  refreshLabel,
  listDirectory,
  onOpenFile,
  onAttachPath,
  onInsertMention,
  onRemoveReference,
  onAddFiles,
  onChangeWorkspace,
  onRefresh,
  onStartFolder,
  onFileChanged,
}: WorkspaceFilesPanelProps) {
  const zh = /^zh/i.test(lang)
  const t = (cn: string, en: string) => (zh ? cn : en)
  const disclosure = useNavigationDisclosure()
  const [query, setQuery] = useState('')
  const [category, setCategory] = useState<FileFilterCategory>('all')
  const actions = useWorkspaceFileActions({
    workspace,
    zh,
    busy,
    hidden,
    attach: onAttachPath,
    remove: onRemoveReference,
    open: onOpenFile,
    start: onStartFolder,
    refresh: onFileChanged,
  })
  const filter = query.trim().toLocaleLowerCase()
  const filtering = filter.length > 0 || category !== 'all'

  const refSectionKey = navigationKey('files-group', 'references')
  const wsSectionKey = navigationKey('files-group', 'workspace')
  const extSectionKey = navigationKey('files-group', 'external')
  const recentSectionKey = navigationKey('files-group', 'recent')

  // Deduplicate recent BigDogOffice files against already-referenced and workspace files.
  const knownKeys = useMemo(() => {
    const keys = new Set<string>()
    for (const f of referenceFiles) keys.add(referencePathKey(f.path, workspace.root))
    for (const f of localFiles) keys.add(referencePathKey(f.path, workspace.root))
    for (const f of externalFiles) keys.add(referencePathKey(f.path, workspace.root))
    return keys
  }, [referenceFiles, localFiles, externalFiles, workspace.root])

  const uniqueRecent = useMemo(
    () =>
      recentFiles
        .filter((r) => !r.missing && !knownKeys.has(referencePathKey(r.path, workspace.root)))
        .slice(0, 12),
    [recentFiles, knownKeys, workspace.root],
  )

  const matchesQueryAndCat = (
    name: string,
    path: string,
    type?: string,
    isDir = false,
  ): boolean => {
    const qOk =
      !filter ||
      name.toLocaleLowerCase().includes(filter) ||
      path.toLocaleLowerCase().includes(filter)
    if (!qOk) return false
    if (category === 'all') return true
    if (isDir) return false
    return fileCategoryOf(name || path, type) === category
  }

  const filteredRefs = useMemo(
    () =>
      referenceFiles.filter((f) =>
        matchesQueryAndCat(f.name, f.path, f.type, Boolean(f.directory)),
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [referenceFiles, filter, category],
  )

  const fileTree = useMemo(() => buildWorkspaceFileTree(localFiles), [localFiles])
  const filteredTree = useMemo(
    () =>
      filtering
        ? filterTree(fileTree, (e) => matchesQueryAndCat(e.name, e.path, e.type, e.directory))
        : fileTree,
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [fileTree, filtering, filter, category],
  )

  const filteredExternal = useMemo(
    () =>
      filtering
        ? externalFiles.filter((e) => matchesQueryAndCat(e.name, e.path, e.type, e.directory))
        : externalFiles,
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [externalFiles, filtering, filter, category],
  )

  const filteredRecent = useMemo(
    () => uniqueRecent.filter((r) => matchesQueryAndCat(r.name, r.path, r.ext, false)),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [uniqueRecent, filter, category],
  )

  const totalCount = knownKeys.size + uniqueRecent.length
  const visibleTotal =
    filteredRefs.length + filteredTree.length + filteredExternal.length + filteredRecent.length

  const isProjectSpace = workspace.managedProjectId || workspace.source === 'project'

  const categories: Array<{ id: FileFilterCategory; label: string }> = [
    { id: 'all', label: t('全部', 'All') },
    { id: 'doc', label: t('文档', 'Docs') },
    { id: 'sheet', label: t('表格', 'Sheets') },
    { id: 'slide', label: t('演示', 'Slides') },
    { id: 'pdf', label: 'PDF' },
    { id: 'other', label: t('其他', 'Other') },
  ]

  return (
    <section
      className="ai-nav-section ai-nav-files ai-files-panel"
      id={panelId}
      role={panelId?'tabpanel':undefined}
      hidden={hidden}
      aria-label={t('文件与历史文档', 'Files & history')}
    >
      {actions.overlays}
      <div
        className="ai-files-workspace-bar"
        onContextMenu={(e) => actions.context(e, actions.root)}
        {...actions.drop(workspace.root)}
      >
        <button
          type="button"
          className="ai-files-workspace-trigger"
          onClick={onChangeWorkspace}
          title={`${t('切换工作区或文件夹', 'Switch workspace or folder')}: ${workspace.name}`}
        >
          <FolderOpen16Regular aria-hidden="true" />
          <span className="ai-files-workspace-copy">
            <strong>
              {workspace.managedProjectId === 'default'
                ? t('默认工作区', 'Default workspace')
                : workspace.name}
            </strong>
            <small title={workspace.root}>
              {isProjectSpace && workspace.managedProjectId !== 'default'
                ? t('项目空间', 'Project space')
                : workspace.root}
            </small>
          </span>
        </button>
        <div className="ai-nav-actions">
          <button
            type="button"
            className="ai-nav-icon"
            title={t('文件操作', 'File actions')}
            aria-label={t('文件操作', 'File actions')}
            onClick={(e) => actions.context(e, actions.root)}
          >
            <MoreHorizontal16Regular />
          </button>
          <button
            type="button"
            className="ai-nav-icon"
            title={t('折叠全部目录', 'Collapse folders')}
            aria-label={t('折叠全部目录', 'Collapse folders')}
            onClick={() => {
              setQuery('')
              setCategory('all')
              const nodes = Array.from(
                document.querySelectorAll<HTMLElement>(
                  '.ai-files-panel:not([hidden]) summary[data-browser-path]',
                ),
              )
              setNavigationOpen(
                nodes.map((node) =>
                  navigationKey(
                    'workspace-dir',
                    workspace.id,
                    referencePathKey(node.dataset.browserPath!),
                  ),
                ),
                false,
              )
            }}
          >
            <ChevronDoubleUp16Regular />
          </button>
          <button
            type="button"
            className="ai-nav-icon"
            disabled={busy}
            onClick={onAddFiles}
            aria-label={t('添加参考文件', 'Add reference files')}
            title={t('添加参考文件', 'Add reference files')}
          >
            <Add16Regular aria-hidden="true" />
          </button>
          <button
            type="button"
            className="ai-nav-icon"
            onClick={onRefresh}
            aria-label={refreshLabel}
            title={refreshLabel}
          >
            <ArrowClockwise16Regular aria-hidden="true" />
          </button>
        </div>
      </div>

      {totalCount > 0 && (
        <div className="ai-files-controls">
          <label className="ai-nav-search">
            <Search16Regular aria-hidden="true" />
            <input
              type="search"
              aria-label={t('搜索文件', 'Search files')}
              placeholder={t('搜索当前与历史文件', 'Search workspace & recent files')}
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
            {query && (
              <button
                type="button"
                className="ai-nav-search-clear"
                aria-label={t('清空搜索', 'Clear search')}
                onClick={() => setQuery('')}
              >
                <Dismiss16Regular aria-hidden="true" />
              </button>
            )}
          </label>
          <div
            className="ai-files-filter-bar"
            role="group"
            aria-label={t('按类型筛选', 'Filter by type')}
          >
            {categories.map((cat) => (
              <button
                key={cat.id}
                type="button"
                className={'ai-files-filter-chip' + (category === cat.id ? ' active' : '')}
                aria-pressed={category === cat.id}
                onClick={() => setCategory(cat.id)}
              >
                {cat.label}
              </button>
            ))}
          </div>
        </div>
      )}

      <div
        className="workspace-chat-file-list ai-files-scroll"
        onContextMenu={(e) => {
          if (!(e.target as HTMLElement).closest('button,[data-browser-path]'))
            actions.context(e, actions.root)
        }}
      >
        {filtering && visibleTotal === 0 && (
          <div className="ai-files-empty">
            <p className="workspace-chat-muted">{t('没有匹配的文件', 'No matching files')}</p>
            <button
              type="button"
              className="ai-files-empty-btn"
              onClick={() => {
                setQuery('')
                setCategory('all')
              }}
            >
              {t('清除筛选', 'Reset filter')}
            </button>
          </div>
        )}

        {!filtering && totalCount === 0 && (
          <div className="ai-files-empty">
            <p className="workspace-chat-muted">{noFilesLabel}</p>
            <p className="ai-files-empty-hint">
              {t(
                '可直接拖入文件到对话，或点击下方添加本地文档。',
                'Drop files into the chat, or add local documents below.',
              )}
            </p>
            <button
              type="button"
              className="ai-files-empty-btn"
              disabled={busy}
              onClick={onAddFiles}
            >
              <Add16Regular aria-hidden="true" />
              <span>{t('添加参考文件', 'Add files')}</span>
            </button>
          </div>
        )}

        {filteredRefs.length > 0 && (
          <div className="workspace-chat-reference-list ai-files-group">
            <button
              type="button"
              className="ai-files-group-head"
              aria-expanded={filtering || disclosure(refSectionKey, true)}
              onClick={() => setNavigationOpen([refSectionKey], !disclosure(refSectionKey, true))}
            >
              <ChevronRight16Regular className="ai-nav-chevron" aria-hidden="true" />
              <span>{t('本会话引用', 'In this conversation')}</span>
              <small>{filteredRefs.length}</small>
            </button>
            {(filtering || disclosure(refSectionKey, true)) && (
              <div className="ai-files-group-body">
                {filteredRefs.map((file) => (
                  <div
                    className="workspace-chat-file-row referenced"
                    key={file.path}
                    {...actions.row({ path: file.path, directory: false, reference: true })}
                  >
                    <button
                      type="button"
                      className="workspace-chat-file"
                      title={relativeWorkspacePath(file.path, workspace.root) ?? file.path}
                      onClick={() => onOpenFile(file.path)}
                    >
                      <span className={`workspace-chat-file-type ${file.type}`}>
                        {workspaceFileLabel(file)}
                      </span>
                      <span className="workspace-chat-file-name">{file.name}</span>
                    </button>
                    <button
                      type="button"
                      className="ai-nav-icon ai-file-row-action ai-file-mention-btn"
                      title={t('在输入框插入 @引用', 'Insert @mention into input')}
                      aria-label={t(`插入 @${file.name}`, `Insert @${file.name}`)}
                      onClick={() => onInsertMention(file)}
                    >
                      @
                    </button>
                    <button
                      type="button"
                      className="ai-nav-icon ai-file-row-action"
                      disabled={busy}
                      title={t('从本会话移除引用', 'Remove from conversation')}
                      aria-label={t(
                        `从侧栏移除引用 ${file.name}`,
                        `Remove from conversation ${file.name}`,
                      )}
                      onClick={() => onRemoveReference(file.path)}
                    >
                      <Dismiss16Regular aria-hidden="true" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {(filteredTree.length > 0 || (!filtering && localFiles.length === 0 && totalCount > 0)) && (
          <div className="ai-files-group">
            <button
              type="button"
              className="ai-files-group-head"
              aria-expanded={filtering || disclosure(wsSectionKey, true)}
              {...actions.drop(workspace.root, wsSectionKey)}
              onContextMenu={(e) => actions.context(e, actions.root)}
              onClick={() => setNavigationOpen([wsSectionKey], !disclosure(wsSectionKey, true))}
            >
              <ChevronRight16Regular className="ai-nav-chevron" aria-hidden="true" />
              <span>{t('工作区文件', 'Workspace files')}</span>
              <small>{localFiles.length}</small>
            </button>
            {(filtering || disclosure(wsSectionKey, true)) && (
              <div className="ai-files-group-body">
                {filteredTree.length === 0 ? (
                  <p className="workspace-chat-muted ai-files-section-empty">
                    {t('当前工作区目录暂无文件', 'No files in current folder')}
                  </p>
                ) : (
                  filteredTree.map((node) => (
                    <FileTreeBranch
                      actions={actions}
                      key={navigationKey(workspace.id, node.path)}
                      node={node}
                      workspaceId={workspace.id}
                      generation={refreshGeneration}
                      disclosure={disclosure}
                      zh={zh}
                      filtering={filtering}
                      busy={busy}
                      listDirectory={listDirectory}
                      onOpen={onOpenFile}
                      onAttach={onAttachPath}
                    />
                  ))
                )}
              </div>
            )}
          </div>
        )}

        {filteredExternal.length > 0 && (
          <div className="ai-files-group">
            <button
              type="button"
              className="ai-files-group-head"
              aria-expanded={filtering || disclosure(extSectionKey, true)}
              onClick={() => setNavigationOpen([extSectionKey], !disclosure(extSectionKey, true))}
            >
              <ChevronRight16Regular className="ai-nav-chevron" aria-hidden="true" />
              <span>{t('已关联外部文件', 'Linked external files')}</span>
              <small>{filteredExternal.length}</small>
            </button>
            {(filtering || disclosure(extSectionKey, true)) && (
              <div className="ai-files-group-body">
                {filteredExternal.map((entry) => (
                  <FileTreeBranch
                    actions={actions}
                    key={navigationKey(workspace.id, 'registered', entry.path)}
                    workspaceId={workspace.id}
                    generation={refreshGeneration}
                    disclosure={disclosure}
                    zh={zh}
                    filtering={filtering}
                    busy={busy}
                    listDirectory={listDirectory}
                    node={{
                      path: entry.path,
                      name: entry.name,
                      directory: entry.directory,
                      entry,
                      children: [],
                      lazy: entry.directory,
                    }}
                    onOpen={onOpenFile}
                    onAttach={onAttachPath}
                  />
                ))}
              </div>
            )}
          </div>
        )}

        {filteredRecent.length > 0 && (
          <div className="ai-files-group">
            <button
              type="button"
              className="ai-files-group-head"
              aria-expanded={filtering || disclosure(recentSectionKey, true)}
              onClick={() =>
                setNavigationOpen([recentSectionKey], !disclosure(recentSectionKey, true))
              }
            >
              <ChevronRight16Regular className="ai-nav-chevron" aria-hidden="true" />
              <Clock16Regular className="ai-files-group-icon" aria-hidden="true" />
              <span>{t('最近历史文件', 'Recent files')}</span>
              <small>{filteredRecent.length}</small>
            </button>
            {(filtering || disclosure(recentSectionKey, true)) && (
              <div className="ai-files-group-body">
                {filteredRecent.map((entry) => {
                  const type = recentEntryToType(entry.ext)
                  const when = formatRecentTime(entry.mtimeMs, zh)
                  return (
                    <div
                      className="workspace-chat-file-row"
                      key={entry.path}
                      {...actions.row({ path: entry.path, directory: false, recent: true })}
                    >
                      <button
                        type="button"
                        className="workspace-chat-file"
                        title={entry.path}
                        onClick={() => onOpenFile(entry.path)}
                      >
                        <span className={`workspace-chat-file-type ${type}`}>
                          {workspaceFileLabel({ path: entry.path, name: entry.name, type })}
                        </span>
                        <span className="workspace-chat-file-copy">
                          <span className="workspace-chat-file-name">{entry.name}</span>
                          {when && <small className="workspace-chat-file-meta">{when}</small>}
                        </span>
                      </button>
                      <button
                        type="button"
                        className="ai-nav-icon ai-file-row-action"
                        disabled={busy}
                        title={t('引用到当前对话', 'Reference in chat')}
                        aria-label={t(`引用 ${entry.name}`, `Reference ${entry.name}`)}
                        onClick={() => onAttachPath(entry.path)}
                      >
                        <Add16Regular aria-hidden="true" />
                      </button>
                    </div>
                  )
                })}
              </div>
            )}
          </div>
        )}
      </div>
    </section>
  )
}

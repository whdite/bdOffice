import {WorkspaceWelcome} from './DesktopIllustrations'
import { withAttachedSkills } from '@genoffice/agent-core'
import {
  fileCapability,
  fileCapabilityLabel,
  fileExtension,
} from '@genoffice/file-parse/file-types'
import type { SessionContextSelection } from '@genoffice/project-store'
import { ConversationContextPanel } from './ConversationContextPanel'
import { RunReviewCard } from './RunReviewCard'
import { AssistantTaskShelf } from './AssistantTaskShelf'
import { WorkspaceContextCounter } from './WorkspaceContextUsage'
import { ConversationRecords } from './ConversationRecords'
import { WorkspaceToolSteps } from './WorkspaceToolSteps'
import {
  AiModelPicker,
  AiUsageChip,
  AiSkillsMenu,
  AiSkillChips,
  officeTaskCopy,
  useDismissablePopover,
  useEscapeToClose,
  type AiModelPickerBridge,
} from '@genoffice/ui'
import type { AgentContextPreview } from '../../shared/workspace-agent-api'
import { ManagedSessionsPanel } from './ManagedSessionsPanel'
import { MemoryPanel } from './MemoryPanel'
import { SessionDrafts } from './session-drafts'
import { WorkspaceSessionHistory } from './WorkspaceSessionHistory'
import { navigationKey, setNavigationOpen, useNavigationDisclosure } from './navigation-disclosure'
import { Add16Regular, ArrowClockwise16Regular, BookOpen16Regular, ChevronRight16Regular, Dismiss16Regular, Folder16Regular, FolderOpen16Regular, PanelLeftContract16Regular, PanelLeftExpand16Regular } from '@fluentui/react-icons'
import {
  appendFileMentions,
  matchedFileMentions,
  mergeReferenceFiles,
  referencePathKey,
  relativeWorkspacePath,
  workspaceNavigationFiles,
  removeFileMention,
  sessionReferenceFiles,
  type ChatReferenceFile,
} from './workspace-chat-files'
import { useCallback, useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { CSSProperties, PointerEvent as ReactPointerEvent } from 'react'
import type {
  AgentApprovalMode,
  AgentSessionSummary,
  ToolPermissionDecision,
  WorkspaceAgentEvent,
  WorkspaceAgentContext,
  WorkspaceAgentReference,
  WorkspaceDescriptor,
  WorkspaceFileEntry,
  WorkspaceProjectOption,
} from '../../shared/workspace-agent-api'
import type { Lang } from '@genoffice/i18n'
import {
  emptyTimelineState,
  replayTimelineEvents,
  timelineForDisplay,
  reduceTimelineEvent,
  timelineStateFromHistory,
} from './workspace-chat-timeline'
import type { WorkspaceChatTimelineState } from './workspace-chat-timeline'
import { createChatEventBuffer } from './workspace-chat-event-buffer'
import chatIcon from './assets/chat-icon.svg'
import workspaceFolderIcon from './assets/workspace-folder.svg'
import { DogMascot } from './DogMascot'
import { DogIllustration } from './DogIllustration'
import {
  dogEventForAgentEvent,
  dogEventLabel,
  dogVisualForEvent,
  type DogEvent,
  type DogVisual,
} from './dog-assets'
import { useI18n } from './locale'
import {
  isChineseWorkspaceLanguage,
  workspaceChatCopy,
  workspaceErrorText,
  workspacePermissionText,
  workspaceSessionTitle,
  workspaceToolLabel,
} from './workspace-chat-strings'
interface WorkspaceChatSize {
  width: number
  height: number
}
import { WorkspaceReply } from './WorkspaceReply'
import { AgentApprovalControl } from './AgentApprovalControl'
import { openOnboarding } from './onboarding-copy'

declare global {
  interface Window {
    aiOfficeWorkspaceAgent?: import('../../shared/workspace-agent-api').WorkspaceAgentApi
    workspaceAgent?: import('../../shared/workspace-agent-api').WorkspaceAgentApi
  }
}

interface WorkspaceChatProps {
  guideDraft?: { text: string }
  consumeGuideDraft?: () => void
  botChat?: { botId: string; session: AgentSessionSummary; workspace: WorkspaceDescriptor }
  onClose: () => void
  presentation?: 'docked' | 'window' | 'home'
  requestedSession?: { id: string; nonce: number }
  onOpenModelSettings?: () => void
  onPresentationChange?: () => void
  size?: WorkspaceChatSize
  onResize?: (size: WorkspaceChatSize) => void
}

type ResizeAxis = 'chat-width' | 'sidebar'

const DEFAULT_CHAT_SIZE: WorkspaceChatSize = { width: 560, height: 720 }
const SIDEBAR_SIZE_KEY = 'workspace-chat-sidebar-width'

function readStoredNumber(key: string, fallback: number, min: number, max: number): number {
  try {
    const raw = window.localStorage.getItem(key)
    if (raw === null) return fallback
    const value = Number(raw)
    if (Number.isFinite(value)) return Math.min(max, Math.max(min, Math.round(value)))
  } catch {
    // The panel remains usable when localStorage is unavailable.
  }
  return fallback
}

function persistNumber(key: string, value: number): void {
  try {
    window.localStorage.setItem(key, String(value))
  } catch {
    // Ignore storage failures; the current layout remains in memory.
  }
}

const FILE_ICON: Record<string, string> = {
  docx: 'DOC',
  pptx: 'PPT',
  xlsx: 'XLS',
  pdf: 'PDF',
  md: 'MD',
  txt: 'TXT',
  csv: 'CSV',
  json: 'JSON',
}

export function workspaceFileLabel(entry: ChatReferenceFile): string {
  if (entry.type === 'unknown' || entry.type === 'text') {
    const extension = fileExtension(entry.name || fileName(entry.path))
    return extension && /^[a-z0-9]{1,4}$/i.test(extension) ? extension.toUpperCase() : 'FILE'
  }
  return FILE_ICON[entry.type] ?? entry.type.toUpperCase()
}

function fileName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path
}

interface MentionCandidate {
  label: string
  detail: string
  kind: WorkspaceAgentReference['kind']
  path?: string
}

interface MentionRange {
  start: number
  end: number
  query: string
}

export function mentionRangeAtCursor(value: string, cursor: number): MentionRange | null {
  const before = value.slice(0, cursor)
  const match = /(?:^|\s)@([^\s@]*)$/u.exec(before)
  if (!match) return null
  const at = before.lastIndexOf('@')
  return at < 0 ? null : { start: at, end: cursor, query: match[1] ?? '' }
}

function mentionCandidates(
  files: ChatReferenceFile[],
  context: WorkspaceAgentContext | null,
  lang: Lang | string = 'zh',
): MentionCandidate[] {
  const active = context?.activeFile
  const editor = active?.editor
  const chinese = isChineseWorkspaceLanguage(lang)
  const labels = chinese
    ? {
        workspace: '项目',
        document: '当前文档',
        selection: '当前选区',
        page: '当前页',
        sheet: '当前工作表',
      }
    : {
        workspace: 'Workspace',
        document: 'Current document',
        selection: 'Current selection',
        page: 'Current page',
        sheet: 'Current sheet',
      }
  const names = new Map<string, number>()
  for (const file of files) names.set(file.name, (names.get(file.name) ?? 0) + 1)
  return [
    {
      label: labels.workspace,
      detail: context?.workspaceName ?? (chinese ? '工作区' : 'Workspace'),
      kind: 'workspace' as const,
    },
    ...(active
      ? [
          {
            label: labels.document,
            detail: active.path,
            kind: 'current-document' as const,
            path: active.path,
          },
        ]
      : []),
    ...(active && editor?.selection
      ? [
          {
            label: labels.selection,
            detail: active.path,
            kind: 'current-selection' as const,
            path: active.path,
          },
        ]
      : []),
    ...(active && (editor?.currentPage || editor?.currentSlide)
      ? [
          {
            label: labels.page,
            detail: `${active.path} · ${
              editor.currentSlide
                ? `${chinese ? '幻灯片' : 'Slide'} ${editor.currentSlide}`
                : `${chinese ? '第' : 'Page'} ${editor.currentPage}${chinese ? ' 页' : ''}`
            }`,
            kind: 'current-page' as const,
            path: active.path,
          },
        ]
      : []),
    ...(active && editor?.currentSheet
      ? [
          {
            label: labels.sheet,
            detail: `${editor.currentSheet}${editor.currentRange ? `!${editor.currentRange}` : ''}`,
            kind: 'current-sheet-range' as const,
            path: active.path,
          },
        ]
      : []),
    ...files.map((file) => ({
      label:
        (names.get(file.name) ?? 0) > 1 || Object.values(labels).includes(file.name)
          ? file.path
          : file.name,
      detail: file.path,
      kind: 'file' as const,
      path: file.path,
    })),
  ]
}

export function buildAgentReferences(
  text: string,
  files: ChatReferenceFile[],
  context: WorkspaceAgentContext | null,
  lang: Lang | string = 'zh',
): WorkspaceAgentReference[] {
  const active = context?.activeFile
  const editor = active?.editor
  const chinese = isChineseWorkspaceLanguage(lang)
  const labels = chinese
    ? {
        workspace: '项目',
        document: '当前文档',
        selection: '当前选区',
        page: '当前页',
        sheet: '当前工作表',
      }
    : {
        workspace: 'Workspace',
        document: 'Current document',
        selection: 'Current selection',
        page: 'Current page',
        sheet: 'Current sheet',
      }
  const result: WorkspaceAgentReference[] = []
  const candidates = mentionCandidates(files, context, lang)
  const matched = matchedFileMentions(
    text,
    candidates.flatMap((candidate) =>
      candidate.kind === 'file' && candidate.path
        ? [candidate.label, candidate.path]
        : [candidate.label],
    ),
  )
  const mentioned = (label: string) => matched.has(label)
  if (mentioned(labels.workspace)) result.push({ kind: 'workspace', label: `@${labels.workspace}` })
  if (active && mentioned(labels.document))
    result.push({
      kind: 'current-document',
      label: `@${labels.document}`,
      path: active.path,
      type: active.type,
    })
  if (active && editor?.selection && mentioned(labels.selection))
    result.push({
      kind: 'current-selection',
      label: `@${labels.selection}`,
      path: active.path,
      type: active.type,
      selection: editor.selection,
    })
  if (active && mentioned(labels.page) && (editor?.currentPage || editor?.currentSlide))
    result.push({
      kind: 'current-page',
      label: `@${labels.page}`,
      path: active.path,
      type: active.type,
      ...(editor.currentPage ? { page: editor.currentPage } : {}),
      ...(editor.currentSlide ? { slide: editor.currentSlide } : {}),
    })
  if (active && editor?.currentSheet && mentioned(labels.sheet))
    result.push({
      kind: 'current-sheet-range',
      label: `@${labels.sheet}`,
      path: active.path,
      type: active.type,
      sheet: editor.currentSheet,
      ...(editor.currentRange ? { range: editor.currentRange } : {}),
    })
  for (const candidate of candidates.filter((candidate) => candidate.kind === 'file')) {
    if (!candidate.path || (!mentioned(candidate.label) && !mentioned(candidate.path))) continue
    const file = files.find((entry) => entry.path === candidate.path)
    if (file)
      result.push({
        kind: 'file',
        label: `@${mentioned(candidate.label) ? candidate.label : candidate.path}`,
        path: file.path,
        type: file.type,
      })
  }
  return result.slice(0, 24)
}

interface FileTreeNode {
  path: string
  name: string
  directory: boolean
  entry?: WorkspaceFileEntry
  children: FileTreeNode[]
  lazy?: boolean
}

function buildFileTree(entries: WorkspaceFileEntry[]): FileTreeNode[] {
  const root: FileTreeNode = { path: '', name: '', directory: true, children: [] }
  const byPath = new Map<string, FileTreeNode>([['', root]])
  const ensureDirectory = (path: string): FileTreeNode => {
    const normalized = path.replace(/\\/g, '/').replace(/^\.\//, '').replace(/\/$/, '')
    if (!normalized) return root
    const existing = byPath.get(normalized)
    if (existing) return existing
    const parentPath = normalized.slice(0, Math.max(0, normalized.lastIndexOf('/')))
    const parent = ensureDirectory(parentPath)
    const node: FileTreeNode = {
      path: normalized,
      name: fileName(normalized),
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
    const node: FileTreeNode = {
      path,
      name: entry.name || fileName(path),
      directory: false,
      entry,
      children: [],
    }
    parent.children.push(node)
    byPath.set(path, node)
  }
  const sort = (nodes: FileTreeNode[]) => {
    nodes.sort((a, b) => {
      if (a.directory !== b.directory) return a.directory ? -1 : 1
      return a.name.localeCompare(b.name, undefined, { sensitivity: 'base' })
    })
    nodes.forEach((node) => sort(node.children))
  }
  sort(root.children)
  return root.children
}

function FileTreeBranch({
  node,
  onOpen,
  workspaceId,
  generation,
  disclosure,
  zh,
  depth = 0,
}: {
  node: FileTreeNode
  onOpen(path: string): void
  workspaceId: string
  generation: number
  disclosure: ReturnType<typeof useNavigationDisclosure>
  zh: boolean
  depth?: number
}) {
  const branch = navigationKey('workspace-dir', workspaceId, referencePathKey(node.path))
  const open = disclosure(branch, !node.lazy && depth === 0)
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
    workspaceAgentApi()
      .listFiles({ path: node.path, recursive: false })
      .then((entries) => {
        if (alive) setResult({ branch, generation, entries })
      })
      .catch((error) => {
        if (alive) setResult({ branch, generation, error: String(error) })
      })
    return () => {
      alive = false
    }
  }, [branch, generation, node.lazy, node.path, open, cached])
  if (node.directory) {
    const children = node.lazy
      ? (cached?.entries ?? []).map((entry): FileTreeNode => ({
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
        <div id={id} className="workspace-chat-tree-children">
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
                  key={child.path}
                  node={child}
                  onOpen={onOpen}
                  workspaceId={workspaceId}
                  generation={generation}
                  disclosure={disclosure}
                  zh={zh}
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
  return (
    <button
      type="button"
      className="workspace-chat-file"
      style={{ paddingInlineStart: 8 + depth * 12 }}
      onClick={() => onOpen(entry.path)}
      title={`${entry.path}\n${fileCapabilityLabel(fileCapability(entry.name || entry.path), zh)}`}
      data-file-read={fileCapability(entry.name || entry.path).read}
      data-file-open={fileCapability(entry.name || entry.path).open}
    >
      <span className={`workspace-chat-file-type ${entry.type}`}>{workspaceFileLabel(entry)}</span>
      <span className="workspace-chat-file-name">{entry.name || fileName(entry.path)}</span>
      {fileCapability(entry.name || entry.path).edit === 'none' && (
        <small className="file-capability-tag">
          {fileCapability(entry.name || entry.path).preview === 'metadata'
            ? zh
              ? '仅信息'
              : 'Info'
            : fileCapability(entry.name || entry.path).preview === 'image'
              ? zh
                ? '图像'
                : 'Image'
              : zh
                ? '只读'
                : 'Read-only'}
        </small>
      )}
    </button>
  )
}

function workspaceAgentApi(): import('../../shared/workspace-agent-api').WorkspaceAgentApi {
  const api = window.workspaceAgent ?? window.aiOfficeWorkspaceAgent
  if (!api) throw new Error('Workspace Agent is unavailable.')
  return api
}

function dogVisualForTimeline(timeline: WorkspaceChatTimelineState): DogVisual {
  const latest = timeline.items[timeline.items.length - 1]
  if (latest?.kind === 'meme') return { mood: latest.mood, frame: latest.frame }
  if (latest?.kind === 'run')
    return dogVisualForEvent(
      latest.run.state === 'undo-failed'
        ? 'error'
        : latest.run.state === 'undone'
          ? 'cancelled'
          : 'done',
    )
  if (latest?.kind === 'tool' && latest.state === 'failed') return dogVisualForEvent('error')
  if (latest?.kind === 'file') {
    return dogVisualForEvent(
      latest.operation === 'read' ? 'read' : latest.operation === 'created' ? 'created' : 'write',
    )
  }
  if (latest?.kind === 'permission' && latest.state === 'pending')
    return dogVisualForEvent('approval')
  return dogVisualForEvent('idle')
}

export function WorkspaceChat({
  guideDraft,
  consumeGuideDraft,
  botChat,
  onClose,
  presentation = 'home',
  requestedSession,
  onOpenModelSettings,
  onPresentationChange,
  size = DEFAULT_CHAT_SIZE,
  onResize,
}: WorkspaceChatProps) {
  const { lang } = useI18n()
  const copy = useMemo(() => workspaceChatCopy(lang), [lang])
  const displayError = useCallback(
    (cause: unknown, fallback = copy.agentFailed): string => {
      const message = cause instanceof Error ? cause.message : String(cause)
      return (
        officeTaskCopy(lang).reason(message.split(/[: ]/).at(-1)) ??
        (workspaceErrorText(message, lang) || fallback)
      )
    },
    [copy.agentFailed, lang],
  )
  const [workspace, setWorkspace] = useState<WorkspaceDescriptor | null>(botChat?.workspace ?? null)
  const [files, setFiles] = useState<WorkspaceFileEntry[]>([])
  const [sessions, setSessions] = useState<AgentSessionSummary[]>([])
  const [sessionManagerOpen, setSessionManagerOpen] = useState(false)
  const [advancedSessions, setAdvancedSessions] = useState(false)
  const directHistoryManager = useRef(false)
  const [creatingSession, setCreatingSession] = useState(false)
  const createLock = useRef(false)
  const sessionSwitchQueue = useRef<Promise<void> | null>(null)
  const [switchingSession, setSwitchingSession] = useState(false)
  const actionOpener = useRef<HTMLButtonElement | null>(null)
  const disclosure = useNavigationDisclosure()
  const filesSection = navigationKey('workspace-files')
  const filesRegion = useId()
  const [contextOpen, setContextOpen] = useState(false)
  const [contextPreview, setContextPreview] = useState<AgentContextPreview | null>(null)
  const [contextLoadingError, setContextLoadingError] = useState<string | null>(null)
  const [contextSaving, setContextSaving] = useState(false)
  const contextPanelId = useId()
  const contextTriggerRef = useRef<HTMLButtonElement>(null)
  const contextLayerRef = useRef<HTMLDivElement>(null)
  const memoryOpenerRef = useRef<HTMLButtonElement | null>(null)
  const zh = isChineseWorkspaceLanguage(lang)
  const agentLabel = botChat ? (zh ? '大狗 Bot' : 'BigDog Bot') : copy.agent
  const contextLabel = botChat
    ? zh
      ? '本轮文件'
      : 'Context files'
    : zh
      ? '文件与记忆'
      : 'Files & memory'
  const modelBridge = useMemo<AiModelPickerBridge>(
    () => ({
      getSettings: () => window.aiOffice.aiGetSettings(),
      setSettings: (settings, original) => window.aiOffice.setAiSettings(settings, original),
      accountEffort: (update) => window.aiOffice.accountEffort(update),
      onSettingsChanged: (handler) => window.aiOffice.onAiSettingsChanged(handler),
      gskLoggedIn: async () => false,
      openModelSettings: () => onOpenModelSettings?.(),
    }),
    [onOpenModelSettings],
  )
  const [activationEpoch, setActivationEpoch] = useState(0)
  const [activeSessionId, setActiveSessionId] = useState<string | null>(botChat?.session.id ?? null)
  const activeSessionRef = useRef(activeSessionId)
  activeSessionRef.current = activeSessionId
  const [attachingFiles, setAttachingFiles] = useState(false)
  const contextMutationLock = useRef(false)
  const referenceLoadVersion = useRef(0)
  const [contextSelection, setContextSelection] = useState<{
    sessionId: string
    value: SessionContextSelection
  } | null>(null)
  const selectedContext =
    contextSelection?.sessionId === activeSessionId ? contextSelection.value : null
  const referenceFiles = useMemo(
    () => sessionReferenceFiles(selectedContext?.filePaths ?? []),
    [selectedContext?.filePaths],
  )
  const closeContext = () => {
    setContextOpen(false)
    contextTriggerRef.current?.focus({ preventScroll: true })
  }
  useEscapeToClose(contextOpen, closeContext)
  useDismissablePopover(contextOpen, () => setContextOpen(false), {
    inside: () => [contextTriggerRef.current, contextLayerRef.current],
  })
  const mentionFiles = useMemo(
    () => mergeReferenceFiles(files, referenceFiles, workspace?.root),
    [files, referenceFiles, workspace?.root],
  )
  const navigationFiles=useMemo(()=>workspaceNavigationFiles(files,referenceFiles,workspace?.root??''),[files,referenceFiles,workspace?.root])
  const fileTree=useMemo(()=>buildFileTree(navigationFiles.local),[navigationFiles])
  const [dragOver, setDragOver] = useState(false)
  const filePickerRef = useRef<HTMLInputElement>(null)
  const [timeline, setTimeline] = useState(emptyTimelineState)
  const [drafts] = useState(() => new SessionDrafts(window.localStorage))
  useEffect(() => {
    const api = window.managedSessions
    if (!api) return
    let sequence = 0
    const refresh = () => {
      const current = ++sequence
      void api
        .list({ state: 'all' })
        .then((all) => {
          if (current === sequence) drafts.retain(all.map((item) => item.id))
        })
        .catch(() => {})
    }
    refresh()
    const off = api.onChanged(refresh)
    return () => {
      sequence++
      off()
    }
  }, [drafts])
  const [, refreshDraft] = useState(0)
  const input = drafts.read(activeSessionId)
  const setInput = useCallback(
    (value: string) => {
      drafts.write(activeSessionId, value)
      refreshDraft((revision) => revision + 1)
    },
    [drafts, activeSessionId],
  )
  const [attachedSkills, setAttachedSkills] = useState<string[]>([])
  const sendEpoch = useRef(0)
  const [agentContext, setAgentContext] = useState<WorkspaceAgentContext | null>(null)
  const [mentionRange, setMentionRange] = useState<MentionRange | null>(null)
  const [mentionIndex, setMentionIndex] = useState(0)
  const [running, setRunning] = useState(false)
  const [stopping, setStopping] = useState(false)
  const [resolving, setResolving] = useState('')
  const approvalInFlight = useRef(new Set<string>())
  const [preparingSend, setPreparingSend] = useState(false)
  const [approvalMode, setApprovalMode] = useState<AgentApprovalMode>('per-action')
  const [approvalModeSaving, setApprovalModeSaving] = useState(false)
  const [approvalModeReady, setApprovalModeReady] = useState(false)
  const [approvalLoadError, setApprovalLoadError] = useState('')
  const [approvalLoadAttempt, setApprovalLoadAttempt] = useState(0)
  const [sessionAction, setSessionAction] = useState<{
    kind: 'rename' | 'delete'
    session: AgentSessionSummary
  } | null>(null)
  const [sessionName, setSessionName] = useState('')
  const [sessionSaving, setSessionSaving] = useState(false)
  const [sessionError, setSessionError] = useState('')
  const sessionSaveLock = useRef(false)
  const approvalSaveLock = useRef(false)
  const approvalModeRevision = useRef(0)
  const [loading, setLoading] = useState(true)
  const [error, setError] = useState<string | null>(null)
  const [undoingRunId, setUndoingRunId] = useState<string | null>(null)
  const [workspacePickerOpen, setWorkspacePickerOpen] = useState(false)
  const [workspacePickerMode, setWorkspacePickerMode] = useState<'project' | 'folder'>('project')
  const [projectOptions, setProjectOptions] = useState<WorkspaceProjectOption[]>([])
  const [projectOptionsLoading, setProjectOptionsLoading] = useState(false)
  const [sidebarWidth, setSidebarWidth] = useState(() =>
    readStoredNumber(SIDEBAR_SIZE_KEY, 220, 180, 420),
  )
  // A standalone Agent is the full workspace, not a chat-only popout. Keep
  // each presentation's explicit navigation choice across native reparenting.
  const sidebarKey = navigationKey('ai-sidebar',presentation)
  const [drawerOpen, setDrawerOpen] = useState(false)
  const bootstrapped = useRef(false)
  const stopResize = useRef<() => void>(() => {})
  const scrollRef = useRef<HTMLDivElement>(null)
  const followStream = useRef(true)
  const [showLatest, setShowLatest] = useState(false)
  const scrollToLatest = useCallback(() => {
    const list = scrollRef.current
    if (list) list.scrollTop = list.scrollHeight
    followStream.current = true
    setShowLatest(false)
  }, [])
  const followLatest = useCallback(() => {
    if (followStream.current) scrollToLatest()
  }, [scrollToLatest])
  const fileRefreshTimer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const fileRefreshVersion = useRef(0)
  const workspaceLoadVersion = useRef(0)
  const filesWorkspaceId=useRef<string|null>(null)
  const workspaceTitle=workspace?.managedProjectId==='default'&&workspace.name==='Unassigned'?(zh?'默认工作区':'Default workspace'):workspace?.name
  const inputRef = useRef<HTMLTextAreaElement>(null)
  const offered=useRef<{text:string}|undefined>(undefined)
  const fillExample=useCallback((prompt:string)=>{
    // Deliberate click only. Keep existing drafts and never send automatically.
    setInput(input.trim()?input+'\n'+prompt:prompt)
    window.requestAnimationFrame(()=>{
      const node=inputRef.current
      if(!node)return
      node.focus()
      node.setSelectionRange(node.value.length,node.value.length)
      node.dispatchEvent(new Event('input',{bubbles:true}))
    })
  },[input,setInput])
  useEffect(()=>{
    if(!guideDraft||botChat||loading||switchingSession||running||!workspace||offered.current===guideDraft||input.trim())return
    offered.current=guideDraft
    fillExample(guideDraft.text)
    consumeGuideDraft?.()
  },[guideDraft,consumeGuideDraft,botChat,loading,switchingSession,running,workspace,input,fillExample])

  const panelRef = useRef<HTMLElement>(null)
  const mainRef = useRef<HTMLElement>(null)
  const sidebarRef = useRef<HTMLElement>(null)
  const composerRef = useRef<HTMLFormElement>(null)
  const mentionListRef = useRef<HTMLDivElement>(null)
  const mentionListId = useId()
  const [layout, setLayout] = useState({
    // The fallback size is for the floating composer, not the measured Home pane.
    panelWidth: 0,
    width: size.width,
    height: size.height,
  })
  // The narrow drawer is transient. Resizing must not overwrite desktop preferences.
  const compactPanel = layout.panelWidth > 0 && layout.panelWidth <= 680
  const sidebarOpen = !botChat && (compactPanel ? drawerOpen : disclosure(sidebarKey, true))
  const [mentionPlacement, setMentionPlacement] = useState({ side: 'above', height: 280 })
  const initialDogVisual = dogVisualForEvent('idle')
  const [dogVisual, setDogVisual] = useState<DogVisual>(initialDogVisual)
  const dogVisualRef = useRef<DogVisual>(initialDogVisual)
  const dogReceivedAt = useRef(0)
  const pendingDogVisual = useRef<DogVisual | null>(null)
  const dogTransitionTimer = useRef<ReturnType<typeof setTimeout> | null>(null)

  const resizeComposer = useCallback(() => {
    const node = inputRef.current
    if (!node) return
    node.style.height = 'auto'
    const maxHeight = Math.min(190, Math.max(50, Math.floor(layout.height * 0.24)))
    const nextHeight = Math.min(maxHeight, Math.max(50, node.scrollHeight))
    node.style.height = `${nextHeight}px`
    node.style.overflowY = node.scrollHeight > maxHeight ? 'auto' : 'hidden'
  }, [layout.height])

  useLayoutEffect(() => {
    const main = mainRef.current,
      panel = panelRef.current
    if (!main || !panel) return
    const measure = () => {
      if (!main.clientWidth || !main.clientHeight) return
      const next = {
        panelWidth: panel.clientWidth,
        width: main.clientWidth,
        height: main.clientHeight,
      }
      setLayout((current) =>
        current.panelWidth === next.panelWidth &&
        current.width === next.width &&
        current.height === next.height
          ? current
          : next,
      )
    }
    measure()
    const observer = new ResizeObserver(measure)
    observer.observe(main)
    observer.observe(panel)
    return () => observer.disconnect()
  }, [loading, workspace?.id])

  useLayoutEffect(() => {
    resizeComposer()
  }, [input, resizeComposer, layout.width])

  const resizePanel = useCallback(
    (axis: ResizeAxis, event: ReactPointerEvent<HTMLElement>) => {
      if (!onResize && axis === 'chat-width') return
      event.preventDefault()
      stopResize.current()
      const target = event.currentTarget
      target.setPointerCapture?.(event.pointerId)
      // The native view's origin moves while its left edge is dragged.
      const startX = event.screenX
      const startSize = { ...size }
      const startSidebar = sidebarRef.current?.clientWidth ?? sidebarWidth
      const panel = panelRef.current
      const scale = panel?.clientWidth ? panel.getBoundingClientRect().width / panel.clientWidth : 1
      const move = (nextEvent: PointerEvent): void => {
        const dx = nextEvent.screenX - startX
        if (axis === 'chat-width') {
          onResize?.({ width: startSize.width - dx, height: startSize.height })
        }
        if (axis === 'sidebar') {
          const max = Math.max(
            180,
            Math.min(420, Math.floor(layout.panelWidth * 0.38), layout.panelWidth - 286),
          )
          const next = Math.min(max, Math.max(180, Math.round(startSidebar + dx / scale)))
          setSidebarWidth(next)
          persistNumber(SIDEBAR_SIZE_KEY, next)
        }
      }
      const stop = (): void => {
        window.removeEventListener('pointermove', move)
        window.removeEventListener('pointerup', stop)
        window.removeEventListener('pointercancel', stop)
        window.removeEventListener('blur', stop)
        target.removeEventListener('lostpointercapture', stop)
        if (target.hasPointerCapture?.(event.pointerId))
          target.releasePointerCapture(event.pointerId)
        document.body.classList.remove('workspace-chat-resizing')
      }
      document.body.classList.add('workspace-chat-resizing')
      window.addEventListener('pointermove', move)
      window.addEventListener('pointerup', stop, { once: true })
      window.addEventListener('pointercancel', stop, { once: true })
      window.addEventListener('blur', stop, { once: true })
      target.addEventListener('lostpointercapture', stop, { once: true })
      stopResize.current = stop
    },
    [onResize, sidebarWidth, size, layout.panelWidth],
  )

  useEffect(() => () => stopResize.current(), [])

  const applyDogVisual = useCallback((next: DogVisual) => {
    if (dogVisualRef.current.frame === next.frame && dogVisualRef.current.mood === next.mood) return
    dogVisualRef.current = next
    setDogVisual(next)
  }, [])

  const setDogEvent = useCallback(
    (event: DogEvent) => {
      const next = dogVisualForEvent(event)
      if (event === 'received') {
        if (dogTransitionTimer.current) clearTimeout(dogTransitionTimer.current)
        dogTransitionTimer.current = null
        pendingDogVisual.current = null
        dogReceivedAt.current = Date.now()
        applyDogVisual(next)
        return
      }

      // Keep the acknowledgement frame on screen long enough to be perceived
      // when the runtime emits `assistant.message` and `agent.status` back to
      // back. This is a bounded transition, never an automatic carousel.
      const elapsed = Date.now() - dogReceivedAt.current
      if (dogVisualRef.current.mood === 'received' && elapsed < 360) {
        pendingDogVisual.current = next
        if (!dogTransitionTimer.current) {
          dogTransitionTimer.current = setTimeout(() => {
            dogTransitionTimer.current = null
            const pending = pendingDogVisual.current
            pendingDogVisual.current = null
            if (pending) applyDogVisual(pending)
          }, 360 - elapsed)
        }
        return
      }
      pendingDogVisual.current = null
      applyDogVisual(next)
    },
    [applyDogVisual],
  )

  const resetDogVisual = useCallback(() => {
    if (dogTransitionTimer.current) clearTimeout(dogTransitionTimer.current)
    dogTransitionTimer.current = null
    pendingDogVisual.current = null
    dogReceivedAt.current = 0
    applyDogVisual(dogVisualForEvent('idle'))
  }, [applyDogVisual])

  const applyDogEvent = useCallback(
    (event: WorkspaceAgentEvent) => {
      const visualEvent = dogEventForAgentEvent(event, dogVisualRef.current)
      if (visualEvent) setDogEvent(visualEvent)
    },
    [setDogEvent],
  )

  const refreshAgentContext = useCallback(async () => {
    try {
      const next = await workspaceAgentApi().getContext()
      setAgentContext(next)
      return next
    } catch {
      setAgentContext(null)
      return null
    }
  }, [])
  useEffect(() => {
    void refreshAgentContext()
  }, [refreshAgentContext, requestedSession?.nonce])

  const visibleMentions = useMemo(() => {
    if (!mentionRange) return []
    const query = mentionRange.query.toLocaleLowerCase()
    return mentionCandidates(mentionFiles, agentContext, lang)
      .filter(
        (candidate) =>
          !query ||
          candidate.label.toLocaleLowerCase().includes(query) ||
          candidate.detail.toLocaleLowerCase().includes(query),
      )
      .slice(0, 12)
  }, [agentContext, mentionFiles, lang, mentionRange])
  const mentionsOpen = !!mentionRange && visibleMentions.length > 0
  useDismissablePopover(mentionsOpen, () => setMentionRange(null), {
    inside: () => [inputRef.current, mentionListRef.current],
    escape: true,
  })
  useLayoutEffect(() => {
    if (!mentionsOpen) return
    const input = inputRef.current,
      main = mainRef.current,
      composer = composerRef.current
    if (!input || !main || !composer) return
    const place = () => {
      const anchor = input.getBoundingClientRect(),
        bounds = main.getBoundingClientRect()
      const scale = main.clientWidth ? bounds.width / main.clientWidth : 1
      if (!scale) return
      const above = Math.max(0, (anchor.top - bounds.top) / scale - 8)
      const below = Math.max(0, (bounds.bottom - anchor.bottom) / scale - 8)
      const side = above >= below ? 'above' : 'below'
      const height = Math.floor(Math.min(300, side === 'above' ? above : below))
      setMentionPlacement((current) =>
        current.side === side && current.height === height ? current : { side, height },
      )
    }
    place()
    const observer = new ResizeObserver(place)
    observer.observe(input)
    observer.observe(main)
    observer.observe(composer)
    window.addEventListener('scroll', place, true)
    window.addEventListener('resize', place)
    return () => {
      observer.disconnect()
      window.removeEventListener('scroll', place, true)
      window.removeEventListener('resize', place)
    }
  }, [mentionsOpen, input, layout.width, layout.height])
  useLayoutEffect(() => {
    const list = mentionListRef.current
    const row = list?.children[Math.min(mentionIndex, visibleMentions.length - 1)] as
      HTMLElement | undefined
    if (!list || !row) return
    if (row.offsetTop < list.scrollTop) list.scrollTop = row.offsetTop
    else if (row.offsetTop + row.offsetHeight > list.scrollTop + list.clientHeight)
      list.scrollTop = row.offsetTop + row.offsetHeight - list.clientHeight
  }, [mentionIndex, visibleMentions, mentionPlacement.height])

  const refreshFiles = useCallback(
    async (showError = true) => {
      const version = ++fileRefreshVersion.current
      try {
        const nextFiles = await workspaceAgentApi().listFiles({ recursive: true })
        if (version === fileRefreshVersion.current) setFiles(nextFiles)
      } catch (cause) {
        if (showError && version === fileRefreshVersion.current) setError(displayError(cause))
      }
    },
    [displayError],
  )

  const scheduleFilesRefresh = useCallback(() => {
    if (fileRefreshTimer.current) clearTimeout(fileRefreshTimer.current)
    fileRefreshTimer.current = setTimeout(() => {
      fileRefreshTimer.current = null
      void refreshFiles(false)
    }, 180)
  }, [refreshFiles])

  const loadWorkspace = useCallback(
    async (descriptor: WorkspaceDescriptor | null, preferredSession?: string) => {
      const loadVersion = ++workspaceLoadVersion.current
      const fileVersion = ++fileRefreshVersion.current
      if (filesWorkspaceId.current !== (descriptor?.id ?? null)) {
        filesWorkspaceId.current = descriptor?.id ?? null
        setFiles([])
      }
      setWorkspace(descriptor)
      if (!descriptor) {
        setFiles([])
        setAgentContext(null)
        setSessions([])
        setActiveSessionId(null)
        setTimeline(emptyTimelineState())
        return
      }
      const api = workspaceAgentApi()
      // File discovery can be slow on large or remote save folders. It must not
      // keep a new conversation or connection setup waiting for the file tree.
      void api
        .listFiles({ recursive: true })
        .then((nextFiles) => {
          if (
            loadVersion === workspaceLoadVersion.current &&
            fileVersion === fileRefreshVersion.current
          )
            setFiles(nextFiles)
        })
        .catch(() => {
          if (
            loadVersion === workspaceLoadVersion.current &&
            fileVersion === fileRefreshVersion.current
          )
            setFiles([])
        })
      const [nextSessions, nextContext] = await Promise.all([
        botChat ? Promise.resolve([botChat.session]) : api.listSessions(),
        api.getContext().catch(() => null),
      ])
      if (loadVersion !== workspaceLoadVersion.current) return
      setSessions(nextSessions)
      setAgentContext(nextContext)
      setActiveSessionId(
        (current) =>
          botChat?.session.id ??
          drafts.restoreSelection(
            preferredSession ?? current,
            nextSessions
              .filter((session) => session.workspaceId === descriptor.id)
              .map((session) => session.id),
          ),
      )
    },
    [drafts, botChat],
  )

  const refresh = useCallback(async () => {
    setLoading(true)
    setError(null)
    try {
      await loadWorkspace(botChat?.workspace ?? (await workspaceAgentApi().getWorkspace()))
    } catch (cause) {
      setError(displayError(cause))
    } finally {
      setLoading(false)
    }
  }, [displayError, loadWorkspace, botChat])

  useEffect(() => {
    if (!requestedSession?.id) return
    sendEpoch.current++
    setAttachedSkills([])
    let alive = true
    const api = workspaceAgentApi()
    void api
      .resumeSession(requestedSession.id)
      .then(async (session) => {
        const ws = await api.getWorkspace()
        if (!alive) return
        await loadWorkspace(ws)
        if (alive) {
          setActiveSessionId(session.id)
          setActivationEpoch((value) => value + 1)
        }
      })
      .catch((cause) => {
        if (alive) setError(displayError(cause))
      })
    return () => {
      alive = false
    }
  }, [requestedSession, loadWorkspace, displayError])
  useEffect(() => {
    let alive = true
    const version = ++referenceLoadVersion.current
    setContextPreview(null)
    setContextLoadingError(null)
    if (activeSessionId)
      void workspaceAgentApi()
        .getContextSelection(activeSessionId)
        .then((selection) => {
          if (alive && version === referenceLoadVersion.current)
            setContextSelection({ sessionId: activeSessionId, value: selection })
        })
        .catch((cause) => {
          if (alive && version === referenceLoadVersion.current)
            setContextLoadingError(displayError(cause))
        })
    if (contextOpen && activeSessionId && workspaceAgentApi().previewContext)
      void workspaceAgentApi()
        .previewContext(activeSessionId)
        .then((p) => {
          if (alive && version === referenceLoadVersion.current) setContextPreview(p)
        })
        .catch(() => {})
    return () => {
      alive = false
    }
  }, [activeSessionId, contextOpen, sessionManagerOpen, displayError])
  const ensureCurrentSession = async () => {
    if (activeSessionRef.current) return activeSessionRef.current
    const epoch = sendEpoch.current
    const session = await workspaceAgentApi().createSession(workspace?.id)
    if (epoch !== sendEpoch.current) throw new Error('The selected conversation changed.')
    activeSessionRef.current = session.id
    drafts.adoptPending(session.id)
    setSessions((current) => [session, ...current.filter((s) => s.id !== session.id)])
    setActiveSessionId(session.id)
    return session.id
  }
  const loadSessionMemory = async (id: string) => {
    const current = await ensureCurrentSession(),
      api = workspaceAgentApi()
    if (current === id) return
    const selected = await api.getContextSelection(current)
    const next = {
      ...selected,
      sessionIds: [...new Set([...selected.sessionIds, id])],
      excludedSessionIds: selected.excludedSessionIds?.filter((source) => source !== id),
    }
    await api.setContextSelection(current, next)
    if (activeSessionRef.current === current)
      setContextSelection({ sessionId: current, value: next })
  }
  const showContext = async () => {
    if (contextOpen) {
      setContextOpen(false)
      return
    }
    try {
      await ensureCurrentSession()
      setMentionRange(null)
      setContextOpen(true)
    } catch (cause) {
      setError(displayError(cause))
    }
  }
  const openMemoryManager = (opener: HTMLButtonElement | null) => {
    directHistoryManager.current = false
    memoryOpenerRef.current = opener
    setContextOpen(false)
    setAdvancedSessions(false)
    setSessionManagerOpen(true)
  }
  const openHistoryManager = (opener: HTMLButtonElement) => {
    memoryOpenerRef.current = opener
    directHistoryManager.current = true
    setContextOpen(false)
    setAdvancedSessions(true)
    setSessionManagerOpen(true)
  }
  const closeMemoryManager = () => {
    setSessionManagerOpen(false)
    requestAnimationFrame(() => memoryOpenerRef.current?.focus({ preventScroll: true }))
  }
  const attachFiles = async (files: File[]) => {
    if (running || contextMutationLock.current || !files.length) return
    const epoch = sendEpoch.current
    contextMutationLock.current = true
    setAttachingFiles(true)
    try {
      setError(null)
      if (files.length > 16)
        throw new Error(
          isChineseWorkspaceLanguage(lang)
            ? '一次最多添加 16 个参考文件。'
            : 'Add up to 16 reference files at a time.',
        )
      const paths: string[] = []
      for (const file of files) {
        const path = window.aiOffice.pathForFile(file)
        if (path) paths.push(path)
        else {
          if (!/^image\/(png|jpeg|webp)$/i.test(file.type))
            throw new Error(
              isChineseWorkspaceLanguage(lang)
                ? '请从本机选择或拖入文件。'
                : 'Choose or drag a local file.',
            )
          const result = await window.aiOffice.addPastedImage(
            await file.arrayBuffer(),
            file.type.split('/')[1]?.replace('jpeg', 'jpg') ?? '',
          )
          paths.push(...result.accepted.map((item) => item.path))
        }
      }
      if (!paths.length || epoch !== sendEpoch.current) return
      const id = await ensureCurrentSession(),
        api = workspaceAgentApi()
      const previous = await api.getContextSelection(id)
      if (epoch !== sendEpoch.current || activeSessionRef.current !== id) return
      const selection = await api.attachContextFiles(id, paths)
      const nextFiles = mergeReferenceFiles(
        mergeReferenceFiles(mentionFiles, selection.addedPaths ?? [], workspace?.root),
        sessionReferenceFiles(selection.filePaths),
        workspace?.root,
      )
      const attached =
        selection.addedPaths?.map((entry) => entry.path) ??
        selection.filePaths.filter(
          (path) =>
            !previous.filePaths.includes(path) ||
            paths.some((source) => referencePathKey(source) === referencePathKey(path)),
        )
      drafts.write(
        id,
        appendFileMentions(
          drafts.read(id),
          attached,
          mentionCandidates(mentionFiles, agentContext, lang),
          mentionCandidates(nextFiles, agentContext, lang),
          workspace?.root,
        ),
      )
      if (epoch === sendEpoch.current && activeSessionRef.current === id) {
        ++referenceLoadVersion.current
        refreshDraft((revision) => revision + 1)
        setContextSelection({ sessionId: id, value: selection })
        setContextLoadingError(null)
        if (selection.addedPaths) {
          const keys = new Set(
            selection.addedPaths.map((entry) => referencePathKey(entry.path, workspace?.root)),
          )
          setFiles((current) => [
            ...current.filter((entry) => !keys.has(referencePathKey(entry.path, workspace?.root))),
            ...selection.addedPaths!,
          ])
        }
        setContextOpen(false)
        setMentionRange(null)
        requestAnimationFrame(() => {
          if (activeSessionRef.current !== id) return
          inputRef.current?.focus()
          const length = inputRef.current?.value.length ?? 0
          inputRef.current?.setSelectionRange(length, length)
        })
      }
    } catch (cause) {
      if (epoch === sendEpoch.current) setError(displayError(cause))
    } finally {
      contextMutationLock.current = false
      setAttachingFiles(false)
    }
  }

  const updateContextSelection = async (
    update: (selection: SessionContextSelection) => SessionContextSelection,
    removedFile?: string,
  ) => {
    const id = activeSessionId,
      epoch = sendEpoch.current
    if (!id || running || contextMutationLock.current) return
    contextMutationLock.current = true
    setContextSaving(true)
    try {
      const api = workspaceAgentApi(),
        selection = await api.getContextSelection(id)
      if (activeSessionRef.current !== id || epoch !== sendEpoch.current) return
      const next = update(selection)
      await api.setContextSelection(id, next)
      if (removedFile)
        drafts.write(
          id,
          removeFileMention(
            drafts.read(id),
            removedFile,
            mentionCandidates(mentionFiles, agentContext, lang),
          ),
        )
      if (activeSessionRef.current !== id || epoch !== sendEpoch.current) return
      const version = ++referenceLoadVersion.current
      setContextSelection({ sessionId: id, value: next })
      if (removedFile) refreshDraft((revision) => revision + 1)
      setContextLoadingError(null)
      setError(null)
      if (contextOpen)
        void api
          .previewContext(id)
          .then((preview) => {
            if (
              activeSessionRef.current === id &&
              epoch === sendEpoch.current &&
              version === referenceLoadVersion.current
            )
              setContextPreview(preview)
          })
          .catch(() => {})
    } catch (cause) {
      if (activeSessionRef.current === id && epoch === sendEpoch.current)
        throw new Error(displayError(cause), { cause })
    } finally {
      contextMutationLock.current = false
      setContextSaving(false)
    }
  }

  const removeReference = (path: string) =>
    updateContextSelection(
      (selection) => ({
        ...selection,
        filePaths: selection.filePaths.filter((file) => file !== path),
      }),
      path,
    )

  const applyEventSideEffects = useCallback(
    (event: WorkspaceAgentEvent) => {
      applyDogEvent(event)
      if (
        event.type === 'document.created' ||
        event.type === 'file.modified' ||
        event.tool?.mutated
      )
        scheduleFilesRefresh()
      if (event.type === 'agent.status') {
        setRunning(event.status === 'running')
        if (event.status !== 'running') setStopping(false)
        if (event.status === 'running' || event.status === 'completed') setError(null)
      }
      if ((event.type === 'agent.status' && event.status !== 'running') || event.type === 'error') {
        void refreshAgentContext()
        if (botChat && event.type !== 'error') return
        const version = workspaceLoadVersion.current
        void workspaceAgentApi()
          .listSessions()
          .then((next) => {
            if (version === workspaceLoadVersion.current) setSessions(next)
          })
          .catch(() => {})
      }
      if (event.type === 'error') {
        setRunning(false)
        setStopping(false)
        setError(displayError(event.error ?? event.text ?? copy.agentFailed))
      }
    },
    [
      applyDogEvent,
      botChat,
      copy.agentFailed,
      displayError,
      scheduleFilesRefresh,
      refreshAgentContext,
    ],
  )

  const handleEvents = useCallback(
    (events: WorkspaceAgentEvent[]) => {
      setTimeline((current) =>
        events.reduce(
          (next, event) => reduceTimelineEvent(next, event, { includeDogMemes: true }),
          current,
        ),
      )
      for (const event of events) applyEventSideEffects(event)
    },
    [applyEventSideEffects],
  )

  useEffect(() => {
    if (bootstrapped.current) return
    bootstrapped.current = true
    void refresh()
  }, [refresh])

  useEffect(() => {
    let alive = true
    let timer: ReturnType<typeof setTimeout> | undefined
    let sequence = 0
    const refreshCatalog = () => {
      if (botChat) return
      clearTimeout(timer)
      timer = setTimeout(() => {
        const current = ++sequence
        const version = workspaceLoadVersion.current
        void workspaceAgentApi()
          .listSessions()
          .then((next) => {
            if (alive && current === sequence && version === workspaceLoadVersion.current) {
              setSessions(next)
              setActiveSessionId((id) =>
                id && !next.some((s) => s.id === id)
                  ? (next.find((s) => s.workspaceId === filesWorkspaceId.current)?.id ?? null)
                  : id,
              )
            }
          })
          .catch(() => {})
      }, 150)
    }
    const off = window.managedSessions?.onChanged(refreshCatalog)
    window.addEventListener('focus', refreshCatalog)
    refreshCatalog()
    return () => {
      alive = false
      clearTimeout(timer)
      off?.()
      window.removeEventListener('focus', refreshCatalog)
    }
  }, [workspace?.id, botChat])

  useEffect(() => {
    let alive = true
    let changed = false
    const getApprovalMode = workspaceAgentApi().getApprovalMode
    setApprovalModeReady(false)
    setApprovalLoadError('')
    if (typeof getApprovalMode !== 'function') {
      setApprovalLoadError(copy.agentFailed)
      return () => {}
    }
    const unsubscribe = workspaceAgentApi().onApprovalModeChanged?.((mode) => {
      if (!alive) return
      changed = true
      approvalModeRevision.current++
      setApprovalMode(mode)
      setApprovalModeReady(true)
      setApprovalLoadError('')
    })
    void getApprovalMode()
      .then((mode) => {
        if (alive && !changed) {
          setApprovalMode(mode)
          setApprovalModeReady(true)
        }
      })
      .catch((cause) => {
        if (alive && !changed) setApprovalLoadError(displayError(cause))
      })
    return () => {
      alive = false
      unsubscribe?.()
    }
  }, [displayError, approvalLoadAttempt, copy.agentFailed])

  useEffect(() => {
    followStream.current = true
    setShowLatest(false)
    setStopping(false)
    setDrawerOpen(false)
    setError(null)
    if (!activeSessionId) {
      setRunning(false)
      setTimeline(emptyTimelineState())
      resetDogVisual()
      return
    }
    let alive = true
    let historyReady = false
    const pendingEvents: WorkspaceAgentEvent[] = []
    const eventBuffer = createChatEventBuffer(handleEvents)
    setRunning(false)
    setTimeline(emptyTimelineState())
    resetDogVisual()
    const api = workspaceAgentApi()
    let through = 0
    const unsubscribe = api.subscribe(activeSessionId, (event) => {
      if (!alive) return
      if (!historyReady) pendingEvents.push(event)
      else if (!event.sequence || event.sequence > through) {
        through = event.sequence ?? through
        eventBuffer.push(event)
      }
    })
    void Promise.all([
      api.getSessionMessages(activeSessionId),
      api.getSessionEvents(activeSessionId).catch(() => [] as WorkspaceAgentEvent[]),
      api.getSessionHistoryPrefix?.(activeSessionId) ?? Promise.resolve([]),
      api.getSessionContextUsage?.(activeSessionId).catch(() => undefined),
    ])
      .then(([history, persistedEvents, importedHistory, contextUsage]) => {
        if (!alive) return
        historyReady = true
        // The initial read can contain compacted snapshots rather than each old
        // delta. Use its high-water mark, not just event ids, to avoid double text.
        through = persistedEvents.at(-1)?.sequence ?? 0
        const buffered = pendingEvents
          .splice(0)
          .filter((event) => !event.sequence || event.sequence > through)
        for (const event of buffered) through = Math.max(through, event.sequence ?? 0)
        // Harness events carry the durable sequence and preserve the actual
        // interleaving of assistant deltas, tool cards, and file activity.
        // Replaying those events as a base avoids appending each persisted
        // assistant delta a second time to the cumulative transcript text.
        // Legacy sessions may have no event log, so retain transcript replay
        // as the compatibility fallback.
        const hasConversationEvents = persistedEvents.some(
          (event) =>
            event.type === 'assistant.message' ||
            event.type === 'assistant.reasoning_summary' ||
            event.type === 'tool.started' ||
            event.type === 'tool.completed' ||
            event.type === 'tool.failed',
        )
        const importedTimeline = timelineStateFromHistory(importedHistory)
        // Imported messages are complete historical turns, not duplicates of this
        // Host's events (a new request may legitimately repeat the same words).
        importedTimeline.items = importedTimeline.items.map((item) => ({
          ...item,
          id: `imported-${item.id}`,
        }))
        const nextTimeline = hasConversationEvents
          ? replayTimelineEvents(importedTimeline, [...persistedEvents, ...buffered], {
              includeDogMemes: true,
            })
          : replayTimelineEvents(
              importedHistory.length ? importedTimeline : timelineStateFromHistory(history),
              [...persistedEvents.filter((event) => event.type === 'usage.updated'), ...buffered],
              {
                includeDogMemes: true,
              },
            )
        if (
          contextUsage &&
          contextUsage.throughSequence >= (nextTimeline.contextUsage?.throughSequence ?? -1)
        )
          nextTimeline.contextUsage = contextUsage
        setTimeline(nextTimeline)
        if (!hasConversationEvents && persistedEvents.length === 0 && buffered.length === 0)
          applyDogVisual(dogVisualForTimeline(nextTimeline))
        // Historical status frames must not trigger hundreds of list/context requests.
        const recent = [...persistedEvents, ...buffered]
        const lifecycle = recent
          .slice()
          .reverse()
          .find((e) => e.type === 'agent.status' || e.type === 'error')
        if (lifecycle) applyEventSideEffects(lifecycle)
        if (lifecycle?.status === 'running') {
          const last = recent.at(-1)
          if (last && last !== lifecycle) applyEventSideEffects(last)
        }
      })
      .catch((cause) => {
        if (!alive) return
        setError(displayError(cause))
        historyReady = true
        handleEvents(pendingEvents.splice(0))
        pendingEvents.length = 0
      })
    return () => {
      alive = false
      eventBuffer.dispose()
      pendingEvents.length = 0
      unsubscribe()
    }
  }, [
    activeSessionId,
    activationEpoch,
    applyDogVisual,
    applyEventSideEffects,
    displayError,
    handleEvents,
    resetDogVisual,
  ])

  useEffect(() => {
    if (!workspace) return
    const unsubscribe =
      workspaceAgentApi().subscribeFiles?.(workspace.id, scheduleFilesRefresh) ?? (() => {})
    const unsubscribeLocations = window.aiOffice.onFolderChanged?.(() => scheduleFilesRefresh())
    const handleFocus = () => {
      scheduleFilesRefresh()
      void refreshAgentContext()
    }
    window.addEventListener('focus', handleFocus)
    return () => {
      unsubscribe()
      unsubscribeLocations?.()
      window.removeEventListener('focus', handleFocus)
    }
  }, [refreshAgentContext, refreshFiles, scheduleFilesRefresh, workspace])

  useLayoutEffect(followLatest, [timeline, followLatest])

  // Keep the end in view across native resize/reparent and composer expansion,
  // but never pull a user away from older messages they intentionally scrolled to.
  useLayoutEffect(() => {
    const node = scrollRef.current
    if (node && followStream.current) node.scrollTop = node.scrollHeight
  }, [layout.width, layout.height, sidebarOpen, input])

  useEffect(
    () => () => {
      if (fileRefreshTimer.current) clearTimeout(fileRefreshTimer.current)
      if (dogTransitionTimer.current) clearTimeout(dogTransitionTimer.current)
    },
    [],
  )

  const createSession = async () => {
    if (!workspace || createLock.current || sessionSwitchQueue.current) return
    createLock.current = true
    setCreatingSession(true)
    const epoch = ++sendEpoch.current
    try {
      const session = await workspaceAgentApi().createSession(workspace.id)
      if (epoch !== sendEpoch.current) return
      setAttachedSkills([])
      setSessions((current) => [session, ...current.filter((item) => item.id !== session.id)])
      setActiveSessionId(session.id)
      setTimeline(emptyTimelineState())
      resetDogVisual()
      setError(null)
      return session
    } catch (cause) {
      setError(displayError(cause))
    } finally {
      createLock.current = false
      setCreatingSession(false)
    }
  }

  const selectSession = (session: AgentSessionSummary) => {
    setDrawerOpen(false)
    const pending = sessionSwitchQueue.current
    if (!pending && session.id === activeSessionRef.current) return
    const epoch = ++sendEpoch.current
    setError(null)
    if (!pending && session.workspaceId === workspace?.id) {
      setAttachedSkills([])
      setActiveSessionId(session.id)
      return
    }
    setSwitchingSession(true)
    const switchTo = (pending ?? Promise.resolve())
      .then(async () => {
        if (epoch !== sendEpoch.current) return
        const api = workspaceAgentApi()
        await api.resumeSession(session.id)
        if (epoch !== sendEpoch.current) return
        const next = await api.getWorkspace()
        if (epoch !== sendEpoch.current) return
        await loadWorkspace(next, session.id)
        if (epoch === sendEpoch.current) setAttachedSkills([])
      })
      .catch((cause) => {
        if (epoch === sendEpoch.current) setError(displayError(cause))
      })
    sessionSwitchQueue.current = switchTo
    void switchTo.finally(() => {
      if (sessionSwitchQueue.current === switchTo) {
        sessionSwitchQueue.current = null
        setSwitchingSession(false)
      }
    })
  }

  const send = async (steer = false) => {
    if (
      stopping ||
      preparingSend ||
      contextMutationLock.current ||
      sessionSwitchQueue.current ||
      createLock.current
    )
      return
    const draft = drafts.takeForSend(activeSessionId)
    if (!draft) return
    refreshDraft((revision) => revision + 1)
    setMentionRange(null)
    setPreparingSend(true)
    let dispatched = false
    let accepted = false
    const epoch = ++sendEpoch.current
    const selectedSkills = [...attachedSkills]
    const text = draft.text.trim()
    scrollToLatest()
    setDrawerOpen(false)
    // Acknowledge the user's instruction immediately, before the async context
    // lookup and IPC round-trip begin.
    setDogEvent('received')
    setRunning(true)
    try {
      if (!steer && window.aiOffice.connectionSetup) {
        const connection = await window.aiOffice.connectionSetup.inspect()
        if (epoch !== sendEpoch.current) return
        if (!connection.usable) {
          setRunning(false)
          resetDogVisual()
          openOnboarding(true)
          return
        }
      }
      let sessionId = activeSessionId
      if (!sessionId && workspace) {
        const session = await workspaceAgentApi().createSession(workspace.id)
        if (epoch !== sendEpoch.current) return
        drafts.adoptPending(session.id)
        setSessions((current) => [session, ...current.filter((item) => item.id !== session.id)])
        setActiveSessionId(session.id)
        sessionId = session.id
      }
      if (!sessionId) {
        setRunning(false)
        setDogEvent('error')
        setError(copy.chooseWorkspaceError)
        return
      }
      const bodies = await Promise.all(
        selectedSkills.map(async (name) => ({ name, body: await window.aiOffice.skillText(name) })),
      )
      const instructions = bodies.length ? withAttachedSkills('', bodies) : undefined
      if (epoch !== sendEpoch.current) return
      const api = workspaceAgentApi()
      const context = botChat
        ? null
        : api.prepareContext
          ? await api.prepareContext()
          : await refreshAgentContext()
      if (epoch !== sendEpoch.current) return
      setAgentContext(context)
      if (context?.documentContextError) throw new Error(context.documentContextError)
      const references = buildAgentReferences(text, mentionFiles, context, lang)
      setError(null)
      const message = {
        requestId: crypto.randomUUID(),
        text,
        ...(context?.documentContext ? { contextId: context.documentContext.id } : {}),
        ...(references.length ? { references } : {}),
        ...(instructions ? { instructions } : {}),
      }
      dispatched = true
      setPreparingSend(false)
      if (botChat && !steer) await window.bigDogBot!.send(botChat.botId, sessionId, message)
      else if (steer) await api.steer(sessionId, message)
      else {
        const receipt = await api.sendFromComposer(sessionId, message)
        accepted = true
        // Host failures have their own durable action card. Keep pre-admission
        // failures in the composer and avoid repeating raw reason codes here.
        if (receipt?.executionError && sendEpoch.current === epoch) {
          setRunning(false)
          if (!officeTaskCopy(lang).reason(receipt.executionError))
            throw new Error(receipt.executionError)
        }
      }
      accepted = true
    } catch (cause) {
      if (epoch !== sendEpoch.current) return
      setRunning(false)
      setDogEvent('error')
      setError(displayError(cause))
    } finally {
      if (!dispatched) setPreparingSend(false)
      drafts.finishSend(draft, accepted)
      if (!accepted) refreshDraft((revision) => revision + 1)
    }
  }

  const openWorkspacePicker = async (mode: 'project' | 'folder' = 'folder') => {
    if (mode === 'project' && window.managedSessions) {
      setWorkspacePickerOpen(false)
      setSessionManagerOpen(true)
      return
    }
    setWorkspacePickerMode(mode)
    setWorkspacePickerOpen(true)
    if (mode !== 'project') return
    setProjectOptionsLoading(true)
    try {
      const api = workspaceAgentApi()
      const next = await api.listProjectWorkspaces?.()
      setProjectOptions(Array.isArray(next) ? next : [])
    } catch (cause) {
      setProjectOptions([])
      setError(displayError(cause))
    } finally {
      setProjectOptionsLoading(false)
    }
  }

  const chooseWorkspace = async () => {
    try {
      setError(null)
      const next = await workspaceAgentApi().openWorkspace()
      if (next) {
        await loadWorkspace(next)
        setWorkspacePickerOpen(false)
      }
    } catch (cause) {
      setError(displayError(cause))
    }
  }

  const chooseProjectWorkspace = async (project: WorkspaceProjectOption) => {
    try {
      setError(null)
      setProjectOptionsLoading(true)
      const next = await workspaceAgentApi().setProjectWorkspace(project.id)
      await loadWorkspace(next)
      setWorkspacePickerOpen(false)
    } catch (cause) {
      setError(displayError(cause))
    } finally {
      setProjectOptionsLoading(false)
    }
  }

  const openFile = async (path: string) => {
    try {
      setError(null)
      await workspaceAgentApi().openFile(path)
    } catch (cause) {
      setError(displayError(cause))
    }
  }

  const cancelRun = async () => {
    if (stopping) return
    sendEpoch.current++
    setPreparingSend(false)
    if (!activeSessionId) {
      setRunning(false)
      return
    }
    setStopping(true)
    try {
      await workspaceAgentApi().cancel(activeSessionId)
    } catch (cause) {
      setError(displayError(cause))
    } finally {
      if (activeSessionRef.current === activeSessionId) {
        setRunning(false)
        setStopping(false)
      }
    }
  }

  const beginSessionAction = (
    kind: 'rename' | 'delete',
    session: AgentSessionSummary,
    opener: HTMLButtonElement,
  ) => {
    if (sessionSaveLock.current) return
    actionOpener.current = opener
    setSessionError('')
    setSessionName(workspaceSessionTitle(session.title, lang))
    setSessionAction({ kind, session })
  }
  const closeSessionAction = () => {
    setSessionAction(null)
    requestAnimationFrame(() => {
      const opener = actionOpener.current
      if (opener?.isConnected) opener.focus({ preventScroll: true })
      else
        sidebarRef.current
          ?.querySelector<HTMLButtonElement>('.ai-nav-disclosure')
          ?.focus({ preventScroll: true })
    })
  }

  const submitSessionAction = async () => {
    if (!sessionAction || sessionSaveLock.current) return
    if (sessionAction.kind === 'rename' && !sessionName.trim()) return
    const { session, kind } = sessionAction
    if (
      kind === 'delete' &&
      sessions.find((item) => item.id === session.id)?.status === 'running'
    ) {
      setSessionError(
        zh
          ? '先停止这个会话，再移至回收站。'
          : 'Stop this conversation before moving it to the recycle bin.',
      )
      return
    }
    sessionSaveLock.current = true
    setSessionSaving(true)
    setSessionError('')
    try {
      if (kind === 'rename') {
        const next = await workspaceAgentApi().renameSession(session.id, sessionName.trim())
        setSessions((current) => current.map((item) => (item.id === next.id ? next : item)))
        closeSessionAction()
        return
      }
      await workspaceAgentApi().deleteSession(session.id)
      const next = await workspaceAgentApi().listSessions()
      setSessions(next)
      if (activeSessionRef.current && !next.some((s) => s.id === activeSessionRef.current)) {
        const neighbor = next.find((s) => s.workspaceId === workspace?.id) ?? next[0]
        setActiveSessionId(null)
        setTimeline(emptyTimelineState())
        resetDogVisual()
        if (neighbor) selectSession(neighbor)
      }
      closeSessionAction()
    } catch (cause) {
      setSessionError(displayError(cause))
    } finally {
      sessionSaveLock.current = false
      setSessionSaving(false)
    }
  }

  const insertMention = (candidate: MentionCandidate) => {
    if (!mentionRange) return
    const next = `${input.slice(0, mentionRange.start)}@${candidate.label} ${input.slice(mentionRange.end)}`
    const cursor = mentionRange.start + candidate.label.length + 2
    setInput(next)
    setMentionRange(null)
    setMentionIndex(0)
    requestAnimationFrame(() => {
      inputRef.current?.focus()
      inputRef.current?.setSelectionRange(cursor, cursor)
    })
  }

  const resolvePermission = async (requestId: string, decision: ToolPermissionDecision) => {
    if (!activeSessionId || approvalInFlight.current.has(requestId)) return
    approvalInFlight.current.add(requestId)
    setResolving(requestId)
    try {
      setError(null)
      await workspaceAgentApi().resolvePermission(activeSessionId, requestId, decision)
    } catch (cause) {
      if (activeSessionRef.current === activeSessionId) setError(displayError(cause))
    } finally {
      approvalInFlight.current.delete(requestId)
      setResolving((current) => (current === requestId ? '' : current))
    }
  }

  const changeApprovalMode = async (next: AgentApprovalMode) => {
    if (next === approvalMode || approvalSaveLock.current || !approvalModeReady) return
    approvalSaveLock.current = true
    const revision = approvalModeRevision.current
    try {
      setError(null)
      setApprovalModeSaving(true)
      const actual = await workspaceAgentApi().setApprovalMode(next)
      if (revision === approvalModeRevision.current) setApprovalMode(actual)
    } catch (cause) {
      throw new Error(displayError(cause), { cause })
    } finally {
      approvalSaveLock.current = false
      setApprovalModeSaving(false)
    }
  }

  const undoRun = async (runId: string) => {
    if (!activeSessionId || undoingRunId) return
    try {
      setError(null)
      setUndoingRunId(runId)
      await workspaceAgentApi().undoRun(activeSessionId, runId)
      await refreshFiles(false)
    } catch (cause) {
      setError(displayError(cause))
    } finally {
      setUndoingRunId(null)
    }
  }

  const openWordReview = async (runId: string, path: string) => {
    const api = workspaceAgentApi()
    if (!activeSessionId || !api.openWordReview) return
    try {
      await api.openWordReview(activeSessionId, runId, path)
    } catch (cause) {
      setError(displayError(cause))
    }
  }

  const panelStyle = {
    '--workspace-chat-sidebar-width': `${sidebarWidth}px`,
    '--conversation-height': `${layout.height}px`,
  } as CSSProperties
  const activeSession = sessions.find((session) => session.id === activeSessionId)
  const activeTitle =
    !activeSession ||
    (!activeSession.messageCount &&
      ['AI BigDog', 'AI 大狗', 'BigDog Agent', '大狗 Agent'].includes(activeSession.title))
      ? isChineseWorkspaceLanguage(lang)
        ? '新对话'
        : 'New conversation'
      : workspaceSessionTitle(activeSession.title || copy.activeSessionFallback, lang)
  const pendingPermission = timeline.items.find(
    (item) => item.kind === 'permission' && item.state === 'pending',
  )
  const activeTool = running
    ? timeline.items
        .slice()
        .reverse()
        .find(
          (item) =>
            item.kind === 'tool' &&
            item.state === 'running' &&
            (!timeline.activeRunId || timeline.activeRunId === item.runId),
        )
    : null
  const waitingReply = !running && timeline.lastStatus === 'waiting_user'
  const pendingQuestion = waitingReply
    ? timeline.items.filter((row) => row.kind === 'message').at(-1)
    : undefined
  const verdict = timeline.resolution
  const needsAttention = !running && ['error', 'interrupted'].includes(timeline.lastStatus ?? '')
  const statusLabel = stopping
    ? zh
      ? '正在停止'
      : 'Stopping'
    : waitingReply
      ? zh
        ? '等待你补充信息'
        : 'Waiting for your reply'
      : needsAttention
        ? verdict?.savedFiles.length
          ? zh
            ? '部分完成'
            : 'Partially completed'
          : copy.needsAttention
        : !running && timeline.lastStatus === 'paused'
          ? zh
            ? '已暂停'
            : 'Paused'
          : !running && timeline.lastStatus === 'cancelled'
            ? copy.workStopped
            : !running && timeline.lastStatus === 'completed'
              ? verdict?.savedFiles.length
                ? zh
                  ? '已保存并核对'
                  : 'Saved and verified'
                : copy.complete
              : pendingPermission
                ? dogEventLabel('approval', lang)
                : activeTool?.kind === 'tool'
                  ? workspaceToolLabel(activeTool.name, lang)
                  : running
                    ? dogEventLabel(
                        dogVisual.mood === 'reading'
                          ? 'read'
                          : dogVisual.mood === 'writing'
                            ? 'write'
                            : 'thinking',
                        lang,
                      )
                    : dogVisual.mood === 'complete'
                      ? copy.complete
                      : dogVisual.mood === 'error'
                        ? copy.needsAttention
                        : copy.ready

  return (
    <aside
      ref={panelRef}
      className={`workspace-chat-panel ai-bigdog-chat presentation-${presentation}${dragOver ? ' is-file-dragover' : ''}`}
      aria-label={botChat ? agentLabel : copy.panelTitle}
      style={panelStyle}
      onDragEnter={(event) => {
        if (event.dataTransfer.types.includes('Files')) {
          event.preventDefault()
          event.stopPropagation()
          if (!running && !contextMutationLock.current) setDragOver(true)
        }
      }}
      onDragOver={(event) => {
        if (event.dataTransfer.types.includes('Files')) {
          event.preventDefault()
          event.stopPropagation()
          event.dataTransfer.dropEffect = running || contextMutationLock.current ? 'none' : 'copy'
        }
      }}
      onDragLeave={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setDragOver(false)
      }}
      onDrop={(event) => {
        if (event.dataTransfer.types.includes('Files')) {
          event.preventDefault()
          event.stopPropagation()
          setDragOver(false)
          void attachFiles(Array.from(event.dataTransfer.files))
        }
      }}
      onKeyDownCapture={(event) => {
        const modifier = /mac/i.test(navigator.platform) ? event.metaKey : event.ctrlKey
        if (
          presentation === 'window' &&
          modifier &&
          !event.altKey &&
          event.key.toLowerCase() === 'w'
        ) {
          event.preventDefault()
          event.stopPropagation()
          onClose()
        }
      }}
    >
      {dragOver && (
        <div className="workspace-chat-file-drop" aria-hidden="true">
          {isChineseWorkspaceLanguage(lang)
            ? '松开以添加 @文件引用'
            : 'Drop to add @file references'}
        </div>
      )}
      <input
        ref={filePickerRef}
        type="file"
        hidden
        multiple
        onChange={(event) => {
          const selected = Array.from(event.currentTarget.files ?? [])
          event.currentTarget.value = ''
          void attachFiles(selected)
        }}
      />
      {presentation === 'docked' && onResize && (
        <div
          className="workspace-chat-resize workspace-chat-resize-width"
          role="separator"
          aria-orientation="vertical"
          aria-label={copy.resizeChat}
          tabIndex={0}
          aria-valuenow={Math.round(size.width)}
          onKeyDown={(event) => {
            if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
              event.preventDefault()
              onResize({ ...size, width: size.width + (event.key === 'ArrowLeft' ? 20 : -20) })
            }
          }}
          onPointerDown={(event) => resizePanel('chat-width', event)}
        />
      )}
      {!botChat && <header className="workspace-chat-header" inert={sessionManagerOpen}>
        <div className="workspace-chat-title-wrap">
          <div className="workspace-chat-title-line">
            <DogMascot
              mood={dogVisual.mood}
              frame={dogVisual.frame}
              compact
              label={false}
              className="ai-bigdog-avatar"
            />
            <div className="workspace-chat-title">{copy.panelTitle}</div>
          </div>
          {presentation !== 'home' && (
            <div className="workspace-chat-workspace-name">
              <button
                type="button"
                className="workspace-chat-workspace-switch"
                onClick={() => void openWorkspacePicker()}
                aria-label={copy.changeWorkspace}
                aria-haspopup="dialog"
                aria-expanded={workspacePickerOpen}
                aria-controls="agent-workspace-picker"
                title={
                  workspace ? `${copy.changeWorkspace}: ${workspaceTitle}` : copy.chooseWorkspace
                }
              >
                <img src={workspaceFolderIcon} alt="" aria-hidden="true" />
                <span className="workspace-chat-workspace-label">{copy.workspacePanel}</span>
                <span className="workspace-chat-workspace-current">
                  {workspaceTitle ?? copy.workspaceFallback}
                </span>
                {workspace && (
                  <span className="workspace-chat-workspace-source">
                    {workspace.managedProjectId || workspace.source === 'project'
                      ? copy.projectSpace
                      : copy.customFolder}
                  </span>
                )}
                <svg
                  width="12"
                  height="12"
                  viewBox="0 0 16 16"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="1.5"
                  aria-hidden="true"
                >
                  <path d="m4 6 4 4 4-4" />
                </svg>
              </button>
            </div>
          )}
        </div>
        <div className="workspace-chat-header-actions">
          {window.managedSessions && (
            <button
              type="button"
              className="workspace-chat-icon-btn ai-bigdog-memory-button"
              onClick={(event) => openMemoryManager(event.currentTarget)}
              aria-label={isChineseWorkspaceLanguage(lang) ? '记忆管理' : 'Memory'}
            >
              <BookOpen16Regular aria-hidden="true"/><span>{zh ? '记忆管理' : 'Memory'}</span>
            </button>
          )}
          {onPresentationChange && (
            <button
              type="button"
              className="workspace-chat-icon-btn"
              onClick={onPresentationChange}
              aria-label={presentation === 'window' ? copy.dockWindow : copy.openWindow}
              data-tip={presentation === 'window' ? copy.dockWindow : copy.openWindow}
            >
              <svg
                width="17"
                height="17"
                viewBox="0 0 24 24"
                fill="none"
                stroke="currentColor"
                strokeWidth="1.6"
                aria-hidden="true"
              >
                {presentation === 'window' ? (
                  <>
                    <rect x="3" y="4" width="18" height="16" rx="2" />
                    <path d="M14 4v16M6 12h5m-2-2 2 2-2 2" />
                  </>
                ) : (
                  <>
                    <path d="M10 5H5a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-5M14 3h7v7M21 3 10 14" />
                  </>
                )}
              </svg>
            </button>
          )}
          {presentation !== 'home' && (
            <button
              className="workspace-chat-icon-btn"
              onClick={onClose}
              aria-label={copy.hideChat}
              data-tip={copy.hideKeepsRunning}
            >
                <Dismiss16Regular aria-hidden="true"/>
            </button>
          )}
        </div>
      </header>}

      {sessionManagerOpen && !advancedSessions && window.managedSessions && (
        <MemoryPanel
          lang={lang}
          currentSessionId={activeSessionId}
          onClose={closeMemoryManager}
          onAdvanced={() => setAdvancedSessions(true)}
        />
      )}
      {sessionManagerOpen && advancedSessions && window.managedSessions && (
        <ManagedSessionsPanel
          currentSessionId={activeSessionId}
          onLoadMemory={async (id) => {
            await loadSessionMemory(id)
            setSessionManagerOpen(false)
            setAdvancedSessions(false)
          }}
          lang={lang}
          onClose={() => directHistoryManager.current ? closeMemoryManager() : setAdvancedSessions(false)}
          onFolder={() => {
            setSessionManagerOpen(false)
            setAdvancedSessions(false)
            void openWorkspacePicker('folder')
          }}
          onResume={async (id) => {
            await loadWorkspace(await workspaceAgentApi().getWorkspace())
            setActiveSessionId(id)
            setActivationEpoch((value) => value + 1)
            setSessionManagerOpen(false)
            setAdvancedSessions(false)
          }}
        />
      )}
      {sessionAction && (
        <form
          className="workspace-chat-inline-review workspace-chat-session-review"
          onSubmit={(event) => {
            event.preventDefault()
            void submitSessionAction()
          }}
          onKeyDown={(event) => {
            if (event.key === 'Escape' && !sessionSaving) {
              event.stopPropagation()
              closeSessionAction()
            }
          }}
        >
          {sessionAction.kind === 'rename' ? (
            <label>
              {copy.renameSession(sessionName)}
              <input
                autoFocus
                value={sessionName}
                disabled={sessionSaving}
                onChange={(event) => setSessionName(event.target.value)}
              />
            </label>
          ) : (
            <p>
              {window.managedSessions
                ? zh
                  ? `将“${workspaceSessionTitle(sessionAction.session.title, lang)}”移至回收站？`
                  : `Move “${workspaceSessionTitle(sessionAction.session.title, lang)}” to the recycle bin?`
                : copy.deleteSession(workspaceSessionTitle(sessionAction.session.title, lang))}
            </p>
          )}
          {sessionError && <p role="alert">{sessionError}</p>}
          <div className="workspace-chat-inline-actions">
            <button
              type="button"
              autoFocus={sessionAction.kind === 'delete'}
              disabled={sessionSaving}
              onClick={closeSessionAction}
            >
              {copy.cancel}
            </button>
            <button
              type="submit"
              className="confirm"
              disabled={sessionSaving || (sessionAction.kind === 'rename' && !sessionName.trim())}
            >
              {sessionSaving
                ? copy.saving
                : sessionAction.kind === 'rename'
                  ? copy.save
                  : window.managedSessions
                    ? zh
                      ? '移至回收站'
                      : 'Move to recycle bin'
                    : copy.delete}
            </button>
          </div>
        </form>
      )}

      {workspacePickerOpen && (
        <div
          className="workspace-chat-picker"
          id="agent-workspace-picker"
          role="dialog"
          aria-label={copy.workspacePickerTitle}
          onKeyDown={(event) => {
            if (event.key === 'Escape') {
              event.stopPropagation()
              setWorkspacePickerOpen(false)
            }
          }}
        >
          <div className="workspace-chat-picker-head">
            <strong>{copy.workspacePickerTitle}</strong>
            <button
              type="button"
              className="workspace-chat-icon-btn"
              onClick={() => setWorkspacePickerOpen(false)}
              aria-label={copy.close}
              data-tip={copy.close}
            >
              &#x2715;
            </button>
          </div>
          <div className="workspace-chat-picker-tabs" role="tablist">
            <button
              type="button"
              role="tab"
              aria-selected={workspacePickerMode === 'project'}
              className={workspacePickerMode === 'project' ? 'active' : ''}
              onClick={() => void openWorkspacePicker('project')}
            >
              {copy.projectWorkspaces}
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={workspacePickerMode === 'folder'}
              className={workspacePickerMode === 'folder' ? 'active' : ''}
              onClick={() => setWorkspacePickerMode('folder')}
            >
              {copy.customFolder}
            </button>
          </div>
          {workspacePickerMode === 'project' ? (
            <div className="workspace-chat-project-options">
              {projectOptionsLoading ? (
                <div className="workspace-chat-muted">{copy.loadingWorkspace}</div>
              ) : projectOptions.length > 0 ? (
                projectOptions.map((project) => (
                  <button
                    type="button"
                    className="workspace-chat-project-option"
                    key={project.id}
                    onClick={() => void chooseProjectWorkspace(project)}
                    disabled={projectOptionsLoading}
                  >
                    <img src={workspaceFolderIcon} alt="" aria-hidden="true" />
                    <span>
                      <strong>{project.name}</strong>
                      <small>{copy.projectFileCount(project.fileCount)}</small>
                    </span>
                  </button>
                ))
              ) : (
                <div className="workspace-chat-muted">{copy.noProjectWorkspaces}</div>
              )}
            </div>
          ) : (
            <div className="workspace-chat-folder-picker">
              <p>{copy.chooseWorkspaceDescription}</p>
              <button
                type="button"
                className="workspace-chat-primary-btn"
                onClick={() => void chooseWorkspace()}
              >
                {copy.chooseFolder}
              </button>
            </div>
          )}
        </div>
      )}

      {loading ? (
        <div className="workspace-chat-empty">{copy.loadingWorkspace}</div>
      ) : !workspace ? (
        <div className="workspace-chat-empty workspace-chat-empty-action">
          <DogIllustration scene="welcome" className="workspace-chat-empty-mascot" />
          <div className="workspace-chat-empty-title">{copy.chooseWorkspace}</div>
          <p>{copy.chooseWorkspaceDescription}</p>
          <button className="workspace-chat-primary-btn" onClick={() => void openWorkspacePicker()}>
            {copy.chooseFolder}
          </button>
        </div>
      ) : (
        <div
          inert={sessionManagerOpen}
          className={`workspace-chat-grid ${sidebarOpen ? 'sidebar-open' : 'sidebar-closed'}`}
        >
          <aside
            className="workspace-chat-sidebar"
            ref={sidebarRef}
            id="agent-workspace-sidebar"
            hidden={!sidebarOpen}
          >
            <WorkspaceSessionHistory
              sessions={sessions}
              activeId={activeSessionId}
              lang={lang}
              creating={creatingSession || switchingSession}
              busy={sessionSaving}
              showing={sidebarOpen && !sessionManagerOpen}
              onSelect={selectSession}
              onCreate={createSession}
              onAction={beginSessionAction}
              onManage={window.managedSessions ? openHistoryManager : undefined}
            />
            <section className="ai-nav-section ai-nav-files">
              <div className="workspace-chat-section-head workspace-chat-files-head ai-nav-head">
                <button
                  type="button"
                  className="ai-nav-disclosure"
                  aria-expanded={disclosure(filesSection)}
                  aria-controls={filesRegion}
                  onClick={() => setNavigationOpen([filesSection], !disclosure(filesSection))}
                >
                  <ChevronRight16Regular className="ai-nav-chevron" />
                  <span>{zh ? '工作区文件' : 'Workspace files'}</span>
                </button>
                <button
                  type="button"
                  className="ai-nav-icon"
                  onClick={() => void refreshFiles()}
                  aria-label={copy.refreshFiles}
                  data-tip={copy.refreshFiles}
                >
                  <ArrowClockwise16Regular aria-hidden="true" />
                </button>
              </div>
              <div className="workspace-chat-file-list" id={filesRegion} hidden={!disclosure(filesSection)}>
                {referenceFiles.length > 0 && (
                  <div className="workspace-chat-reference-list">
                    <div className="workspace-chat-muted">
                      {isChineseWorkspaceLanguage(lang) ? '本会话引用' : 'Conversation references'}
                    </div>
                    {referenceFiles.map((file) => (
                      <button
                        type="button"
                        className="workspace-chat-file"
                        key={file.path}
                        title={relativeWorkspacePath(file.path, workspace.root) ?? file.path}
                        onClick={() => void openFile(file.path)}
                      >
                        <span className={`workspace-chat-file-type ${file.type}`}>
                          {workspaceFileLabel(file)}
                        </span>
                        <span className="workspace-chat-file-name">{file.name}</span>
                      </button>
                    ))}
                  </div>
                )}
                {files.length === 0 && referenceFiles.length === 0 && (
                  <div className="workspace-chat-muted">{copy.noFiles}</div>
                )}
                {fileTree.map((node) => (
                  <FileTreeBranch
                    key={navigationKey(workspace.id, node.path)}
                    node={node}
                    workspaceId={workspace.id}
                    generation={fileRefreshVersion.current}
                    disclosure={disclosure}
                    zh={zh}
                    onOpen={(path) => void openFile(path)}
                  />
                ))}
                {navigationFiles.external.map((entry) => (
                  <FileTreeBranch
                    key={navigationKey(workspace.id, 'registered', entry.path)}
                    workspaceId={workspace.id}
                    generation={fileRefreshVersion.current}
                    disclosure={disclosure}
                    zh={zh}
                    node={{
                      path: entry.path,
                      name: entry.name,
                      directory: entry.directory,
                      entry,
                      children: [],
                      lazy: entry.directory,
                    }}
                    onOpen={(path) => void openFile(path)}
                  />
                ))}
              </div>
            </section>
          </aside>
          <div
            className="workspace-chat-inner-resize workspace-chat-sidebar-resize"
            hidden={!sidebarOpen}
            role="separator"
            aria-orientation="vertical"
            aria-label={copy.resizeWorkspace}
            onPointerDown={(event) => resizePanel('sidebar', event)}
          />

          <section className="workspace-chat-main" ref={mainRef}>
            {!botChat && (
              <div className="workspace-chat-main-head">
                <button
                  type="button"
                  className="workspace-chat-icon-btn workspace-chat-navigation-toggle"
                  aria-label={copy.toggleSidebar}
                  data-tip={copy.toggleSidebar}
                  aria-expanded={sidebarOpen}
                  aria-controls="agent-workspace-sidebar"
                  onClick={() =>
                    compactPanel
                      ? setDrawerOpen(!sidebarOpen)
                      : setNavigationOpen([sidebarKey], !sidebarOpen)
                  }
                >
                  {sidebarOpen ? (
                    <PanelLeftContract16Regular aria-hidden="true" />
                  ) : (
                    <PanelLeftExpand16Regular aria-hidden="true" />
                  )}
                  <span>
                    {presentation === 'home'
                      ? isChineseWorkspaceLanguage(lang)
                        ? '历史与文件'
                        : 'History & files'
                      : copy.workspacePanel}
                  </span>
                </button>
                <div className="workspace-chat-active-title" title={activeTitle}>
                  {activeTitle}
                </div>
                <div
                  className="workspace-chat-activity"
                  role="group"
                  aria-label={isChineseWorkspaceLanguage(lang) ? '任务与记录' : 'Tasks and records'}
                >
                  <ConversationRecords
                    lang={lang}
                    sessionId={activeSessionId}
                    revision={timeline.items
                      .filter((item) => item.kind === 'run')
                      .map((item) =>
                        item.kind === 'run' ? `${item.run.id}:${item.run.state}` : '',
                      )
                      .join('|')}
                    undoingRunId={undoingRunId}
                    onUndo={(runId) => void undoRun(runId)}
                    onWordReview={(runId, path) => void openWordReview(runId, path)}
                    onOpen={(path, artifactId) =>
                      artifactId && activeSessionId && window.aiOfficeTasks
                        ? void window.aiOfficeTasks
                            .openArtifact(activeSessionId, artifactId)
                            .catch((cause) => setError(displayError(cause)))
                        : void openFile(path)
                    }
                  />
                </div>
                {!sidebarOpen && (
                  <button
                    type="button"
                    className="workspace-chat-icon-btn ai-nav-new-session"
                    disabled={creatingSession || switchingSession}
                    onClick={() => void createSession()}
                    aria-label={copy.newSession}
                    data-tip={copy.newSession}
                  >
                    <Add16Regular aria-hidden="true" />
                    <span>{copy.newSession}</span>
                  </button>
                )}
              </div>
            )}
            <div
              className="workspace-chat-scroll"
              ref={scrollRef}
              onScroll={(event) => {
                const node = event.currentTarget
                followStream.current = node.scrollHeight - node.scrollTop - node.clientHeight < 64
                setShowLatest(!followStream.current)
              }}
            >
              {timeline.items.length === 0 && !running && (
                <WorkspaceWelcome
                  bot={!!botChat}
                  zh={zh}
                  title={copy.welcomeTitle}
                  description={copy.welcomeDescription}
                  canInsert={!input.trim() && !loading && !switchingSession && !preparingSend}
                  insert={fillExample}
                />
              )}
              {timelineForDisplay(timeline, running || !!pendingPermission).map((item) => {
                if (item.kind === 'work')
                  return <WorkspaceToolSteps key={item.id} group={item} lang={lang} />
                if (item.kind === 'message') {
                  return (
                    <div className={`workspace-chat-message ${item.role}`} key={item.id}>
                      <div className="workspace-chat-message-role">
                        {item.role === 'assistant' && (
                          <img
                            className="workspace-chat-message-avatar"
                            src={chatIcon}
                            alt=""
                            aria-hidden="true"
                          />
                        )}
                        {item.role === 'user' ? copy.you : agentLabel}
                      </div>
                      <div className="workspace-chat-message-text">
                        {item.role === 'assistant' ? (
                          <WorkspaceReply
                            value={item.text}
                            zh={zh}
                            showFull={item === pendingQuestion}
                          />
                        ) : (
                          item.text
                        )}
                      </div>
                    </div>
                  )
                }
                if (item.kind === 'permission') {
                  return (
                    <div className={`workspace-chat-permission ${item.state}`} key={item.id}>
                      <div className="workspace-chat-permission-copy">
                        <strong>{workspacePermissionText(item.title, lang)}</strong>
                        <span>{workspacePermissionText(item.description, lang)}</span>
                        {item.state === 'pending' && item.round && (
                          <small title={item.round.baseVersion}>
                            {copy.roundApprovalScope} · {item.round.baseVersion.slice(0, 12)}
                          </small>
                        )}
                      </div>
                      {item.state === 'pending' ? (
                        <div className="workspace-chat-permission-actions">
                          <button
                            type="button"
                            disabled={resolving === item.requestId}
                            onClick={() => void resolvePermission(item.requestId, 'deny')}
                          >
                            {copy.deny}
                          </button>
                          <button
                            type="button"
                            className={item.round ? undefined : 'primary'}
                            disabled={resolving === item.requestId}
                            onClick={() => void resolvePermission(item.requestId, 'allow-once')}
                          >
                            {copy.allowOnce}
                          </button>
                          {item.round && (
                            <button
                              type="button"
                              className="primary"
                              disabled={resolving === item.requestId}
                              onClick={() => void resolvePermission(item.requestId, 'allow-round')}
                            >
                              {copy.allowRound}
                            </button>
                          )}
                        </div>
                      ) : (
                        <span className="workspace-chat-permission-state">
                          {item.reason === 'expired'
                            ? copy.expired
                            : item.reason === 'cancelled'
                              ? copy.workStopped
                              : item.state === 'allowed'
                                ? item.round?.approved
                                  ? copy.allowedRound
                                  : copy.allowedOnce
                                : copy.denied}
                        </span>
                      )}
                    </div>
                  )
                }
                if (item.kind === 'run') {
                  return (
                    <RunReviewCard
                      key={item.id}
                      run={item.run}
                      lang={lang}
                      onUndo={(runId) => void undoRun(runId)}
                      onWordReview={(runId, path) => void openWordReview(runId, path)}
                      compact
                      onOpen={(path, artifactId) =>
                        artifactId && activeSessionId && window.aiOfficeTasks
                          ? void window.aiOfficeTasks
                              .openArtifact(activeSessionId, artifactId)
                              .catch((cause) => setError(displayError(cause)))
                          : void openFile(path)
                      }
                      undoing={undoingRunId === item.run.id}
                      undoDisabled={undoingRunId !== null || running}
                    />
                  )
                }
              })}
              {activeSessionId && (
                <AssistantTaskShelf
                  key={activeSessionId}
                  lang={lang}
                  sessionId={activeSessionId}
                  onLayout={followLatest}
                  onComposeReply={() => {
                    scrollToLatest()
                    inputRef.current?.focus()
                  }}
                  activeVerdict={verdict}
                  onOpenFile={(path) => void openFile(path)}
                />
              )}
            </div>
            {showLatest && (
              <div className="agent-jump-anchor">
                <button type="button" className="agent-jump-latest" onClick={scrollToLatest}>
                  <span aria-hidden="true">↓</span>
                  {zh ? '回到最新' : 'Jump to latest'}
                </button>
              </div>
            )}
            {error && (
              <div className="workspace-chat-error" role="alert">
                {error}
              </div>
            )}
            <form
              ref={composerRef}
              className="workspace-chat-composer"
              onSubmit={(event) => {
                event.preventDefault()
                void send(running)
              }}
            >
              <details
                className={`workspace-chat-progress ${running ? 'running' : ''} ${pendingPermission ? 'waiting' : ''}`}
                data-status={
                  pendingPermission || waitingReply
                    ? 'waiting'
                    : running
                      ? 'running'
                      : (timeline.lastStatus ?? 'idle')
                }
              >
                <summary>
                  <span className="workspace-chat-status-dot" aria-hidden="true" />
                  <span role="status">{statusLabel}</span>
                  <span className="workspace-chat-progress-hint">{copy.statusDetails}</span>
                </summary>
                <div className="workspace-chat-progress-detail">
                  <DogMascot mood={dogVisual.mood} frame={dogVisual.frame} compact label={false} />
                  <span>{copy.hideKeepsRunning}</span>
                  {pendingPermission && (
                    <button
                      type="button"
                      className="workspace-chat-secondary-btn"
                      onClick={() => {
                        scrollRef.current
                          ?.querySelector('.workspace-chat-permission.pending')
                          ?.scrollIntoView({ block: 'center' })
                      }}
                    >
                      {copy.viewApproval}
                    </button>
                  )}
                </div>
              </details>
              {guideDraft && input.trim() && (
                <div className="desk-draft-offer">
                  <span>{zh ? '已保留当前草稿' : 'Current draft kept'}</span>
                  <button
                    type="button"
                    disabled={running || loading}
                    onClick={() => {
                      fillExample(guideDraft.text)
                      consumeGuideDraft?.()
                    }}
                  >
                    {zh ? '追加引导示例' : 'Append example'}
                  </button>
                  <button type="button" onClick={consumeGuideDraft}>
                    {zh ? '忽略' : 'Dismiss'}
                  </button>
                </div>
              )}
              <div className="workspace-chat-input-anchor">
                <textarea
                  ref={inputRef}
                  aria-autocomplete="list"
                  aria-controls={mentionsOpen ? mentionListId : undefined}
                  aria-activedescendant={
                    mentionsOpen
                      ? `${mentionListId}-${Math.min(mentionIndex, visibleMentions.length - 1)}`
                      : undefined
                  }
                  onInput={resizeComposer}
                  value={input}
                  onFocus={(event) => {
                    void refreshAgentContext()
                    setMentionRange(
                      mentionRangeAtCursor(
                        event.currentTarget.value,
                        event.currentTarget.selectionStart,
                      ),
                    )
                  }}
                  onBlur={() => window.setTimeout(() => setMentionRange(null), 80)}
                  onChange={(event) => {
                    const value = event.currentTarget.value
                    setInput(value)
                    setMentionRange(mentionRangeAtCursor(value, event.currentTarget.selectionStart))
                    setMentionIndex(0)
                  }}
                  onSelect={(event) => {
                    const node = event.currentTarget
                    setMentionRange(
                      node.selectionStart === node.selectionEnd
                        ? mentionRangeAtCursor(node.value, node.selectionStart)
                        : null,
                    )
                  }}
                  onKeyDown={(event) => {
                    if (event.nativeEvent.isComposing || event.keyCode === 229) return
                    if (mentionRange && visibleMentions.length > 0) {
                      if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
                        event.preventDefault()
                        const direction = event.key === 'ArrowDown' ? 1 : -1
                        setMentionIndex(
                          (current) =>
                            (current + direction + visibleMentions.length) % visibleMentions.length,
                        )
                        return
                      }
                      if (event.key === 'Escape') {
                        event.preventDefault()
                        setMentionRange(null)
                        return
                      }
                      if (event.key === 'Enter' && !event.shiftKey) {
                        event.preventDefault()
                        insertMention(
                          visibleMentions[Math.min(mentionIndex, visibleMentions.length - 1)]!,
                        )
                        return
                      }
                    }
                    if (event.key === 'Enter' && !event.shiftKey) {
                      event.preventDefault()
                      void send(running)
                    }
                  }}
                  placeholder={
                    waitingReply
                      ? zh
                        ? '回复问题，可同时补充文件或技能…'
                        : 'Reply here or add files and skills…'
                      : copy.askPlaceholder
                  }
                  readOnly={switchingSession}
                  onPaste={(event) => {
                    if (event.clipboardData.files.length) {
                      event.preventDefault()
                      void attachFiles(Array.from(event.clipboardData.files))
                    }
                  }}
                  aria-label={copy.messageAria}
                  rows={1}
                />
                {mentionsOpen && (
                  <div
                    ref={mentionListRef}
                    id={mentionListId}
                    className="workspace-chat-mention-picker"
                    role="listbox"
                    aria-label={
                      isChineseWorkspaceLanguage(lang)
                        ? '引用文件与上下文'
                        : 'File and context references'
                    }
                    data-side={mentionPlacement.side}
                    style={{ maxHeight: mentionPlacement.height }}
                  >
                    {visibleMentions.map((candidate, index) => (
                      <button
                        type="button"
                        role="option"
                        tabIndex={-1}
                        id={`${mentionListId}-${index}`}
                        aria-selected={index === Math.min(mentionIndex, visibleMentions.length - 1)}
                        className={
                          index === Math.min(mentionIndex, visibleMentions.length - 1)
                            ? 'active'
                            : ''
                        }
                        key={`${candidate.kind}:${candidate.path ?? candidate.label}`}
                        title={`${candidate.label}\n${candidate.detail}`}
                        onMouseDown={(event) => event.preventDefault()}
                        onClick={() => insertMention(candidate)}
                      >
                        <span>@{candidate.label}</span>
                        <small>{candidate.detail}</small>
                      </button>
                    ))}
                  </div>
                )}
              </div>
              {referenceFiles.length > 0 && (
                <div
                  className="workspace-chat-reference-chips"
                  aria-label={
                    isChineseWorkspaceLanguage(lang)
                      ? '会话参考文件'
                      : 'Conversation reference files'
                  }
                >
                  {referenceFiles.map((file) => (
                    <div className="workspace-chat-reference-chip" key={file.path}>
                      <button
                        type="button"
                        title={file.path}
                        onClick={() => void openFile(file.path)}
                      >
                        @{file.name}
                      </button>
                      <button
                        type="button"
                        disabled={running || attachingFiles || contextSaving}
                        aria-label={`${isChineseWorkspaceLanguage(lang) ? '移除引用' : 'Remove reference'} ${file.name}`}
                        onClick={() =>
                          void removeReference(file.path).catch((cause) =>
                            setError(displayError(cause)),
                          )
                        }
                      >
                        ×
                      </button>
                    </div>
                  ))}
                </div>
              )}
              {attachingFiles && (
                <div className="workspace-chat-muted" role="status">
                  {isChineseWorkspaceLanguage(lang)
                    ? '正在添加文件引用…'
                    : 'Adding file references…'}
                </div>
              )}
              <div className="workspace-chat-composer-actions">
                {(agentContext?.documentContext || agentContext?.documentContextError) && (
                  <div className="workspace-chat-current-document">
                    <span>
                      {agentContext.documentContext?.name ??
                        displayError(agentContext.documentContextError)}
                    </span>
                    {agentContext.documentContext?.dirty && (
                      <span>
                        {isChineseWorkspaceLanguage(lang)
                          ? '含未保存内容'
                          : 'Includes unsaved changes'}
                      </span>
                    )}
                    <button
                      type="button"
                      disabled={running}
                      aria-label={
                        isChineseWorkspaceLanguage(lang)
                          ? '移除当前文档上下文'
                          : 'Remove current document context'
                      }
                      onClick={() => {
                        void workspaceAgentApi()
                          .clearDocumentContext()
                          .then(refreshAgentContext)
                          .catch((cause) => setError(displayError(cause)))
                      }}
                    >
                      ×
                    </button>
                  </div>
                )}
                <div className="workspace-chat-context-summary">
                  <button
                    ref={contextTriggerRef}
                    type="button"
                    className="workspace-chat-context-trigger"
                    aria-label={contextLabel}
                    aria-expanded={contextOpen}
                    aria-controls={contextOpen ? contextPanelId : undefined}
                    onClick={() => void showContext()}
                  >
                    {contextLabel}
                    {referenceFiles.length > 0 && (
                      <span data-file-count="">
                        {referenceFiles.length}{' '}
                        {zh ? '个文件' : referenceFiles.length === 1 ? 'file' : 'files'}
                      </span>
                    )}
                    <svg
                      viewBox="0 0 16 16"
                      width="13"
                      height="13"
                      fill="none"
                      stroke="currentColor"
                      strokeWidth="1.5"
                      aria-hidden="true"
                    >
                      <path d="m4 10 4-4 4 4" />
                    </svg>
                  </button>
                  {!botChat && !contextLoadingError && (!activeSessionId || selectedContext) && (
                    <span
                      className="workspace-chat-context-status"
                      data-enabled={selectedContext?.workspaceMemory ?? true}
                    >
                      {selectedContext?.workspaceMemory === false
                        ? zh
                          ? '自动记忆已关'
                          : 'Auto memory off'
                        : zh
                          ? '自动记忆已开'
                          : 'Auto memory on'}
                    </span>
                  )}
                </div>
                <div className="ai-bigdog-model-actions">
                  {presentation === 'home' && <AiModelPicker bridge={modelBridge} lang={lang} />}
                  {timeline.usage && <AiUsageChip usage={timeline.usage} session lang={lang} />}
                  {!activeSessionId ? (
                    <WorkspaceContextCounter
                      usage={{ historyBytes: 0, messageCount: 0 }}
                      lang={lang}
                    />
                  ) : (
                    timeline.contextUsage?.sessionId === activeSessionId && (
                      <WorkspaceContextCounter
                        usage={timeline.contextUsage}
                        lastInputTokens={timeline.lastInputTokens}
                        lang={lang}
                      />
                    )
                  )}
                  {presentation === 'home' && (
                    <AiSkillsMenu
                      lang={lang}
                      listSkills={() => window.aiOffice.skillsList()}
                      selected={attachedSkills}
                      onToggle={(name) =>
                        setAttachedSkills((previous) =>
                          previous.includes(name)
                            ? previous.filter((n) => n !== name)
                            : [...previous, name],
                        )
                      }
                      onAddFile={() => {
                        if (!running && !contextMutationLock.current) filePickerRef.current?.click()
                      }}
                    />
                  )}
                </div>
                {attachedSkills.length > 0 && (
                  <AiSkillChips
                    listSkills={() => window.aiOffice.skillsList()}
                    names={attachedSkills}
                    lang={lang}
                    onRemove={(name) =>
                      setAttachedSkills((previous) => previous.filter((n) => n !== name))
                    }
                  />
                )}

                <AgentApprovalControl
                  mode={approvalMode}
                  ready={approvalModeReady}
                  saving={approvalModeSaving}
                  onChange={changeApprovalMode}
                  copy={copy}
                  loadError={approvalLoadError}
                  onRetry={() => setApprovalLoadAttempt((attempt) => attempt + 1)}
                  actions={
                    <div className="workspace-chat-send-actions">
                      {running && (
                        <button
                          type="button"
                          className="workspace-chat-secondary-btn"
                          disabled={stopping}
                          onClick={() => void cancelRun()}
                        >
                          {copy.stop}
                        </button>
                      )}
                      <button
                        type="submit"
                        className="workspace-chat-primary-btn"
                        title={copy.enterHint}
                        disabled={
                          attachingFiles ||
                          stopping ||
                          preparingSend ||
                          switchingSession ||
                          creatingSession ||
                          contextSaving ||
                          !input.trim() ||
                          (!activeSessionId && !workspace)
                        }
                      >
                        {waitingReply
                          ? zh
                            ? '回复并继续'
                            : 'Reply and continue'
                          : running
                            ? copy.steer
                            : copy.send}
                      </button>
                    </div>
                  }
                />
              </div>
            </form>
            {contextOpen && activeSessionId && (
              <div ref={contextLayerRef} className="workspace-chat-context-layer">
                <ConversationContextPanel
                  key={activeSessionId}
                  id={contextPanelId}
                  sessionId={activeSessionId}
                  lang={lang}
                  selection={selectedContext}
                  preview={contextPreview}
                  files={referenceFiles}
                  busy={running || attachingFiles || contextSaving}
                  error={contextLoadingError}
                  onClose={closeContext}
                  onManageMemory={
                    window.managedSessions
                      ? () => openMemoryManager(contextTriggerRef.current)
                      : undefined
                  }
                  onAddFiles={() => filePickerRef.current?.click()}
                  onOpenFile={(path) => {
                    setContextOpen(false)
                    void openFile(path)
                  }}
                  onRemoveFile={removeReference}
                  onChange={updateContextSelection}
                />
              </div>
            )}
          </section>
        </div>
      )}
    </aside>
  )
}

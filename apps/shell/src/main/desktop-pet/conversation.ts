import { randomUUID } from 'node:crypto'
import { realpath, stat } from 'node:fs/promises'
import { basename, isAbsolute } from 'node:path'
import type {
  PetCommand,
  PetConversation,
  PetPose,
  PetTask,
  PetTaskRef,
} from '../../shared/desktop-pet-api'
import {
  TASK_TERMINAL_STATES,
  type AssistantTaskView,
  type TaskTargetVersion,
} from '../../shared/assistant-task-api'
import type { AgentInput, WorkspaceAgentEvent } from '../../shared/workspace-agent-api'
import type { WorkspaceAgentRuntime } from '../workspace-agent/service'
import type { AssistantTaskService } from '../agent-tasks/service'
import { petReply, type PetReply } from './summary'
import type { Material } from './material'
import { taskHash } from '../agent-tasks/assistant-store'

type Runtime = Pick<
  WorkspaceAgentRuntime,
  | 'getWorkspace'
  | 'listSessions'
  | 'createSession'
  | 'completedTaskReply'
  | 'subscribeReady'
  | 'getContextSelection'
  | 'setContextSelection'
  | 'addContextFiles'
  | 'taskPermissions'
  | 'resolveTaskPermission'
>
type TaskStore = Pick<
  AssistantTaskService['store'],
  'currentForSession' | 'assertVisible' | 'saveTargets' | 'receiptForRequest'
>
export interface PetServices {
  runtime(): Runtime
  tasks(): { store: TaskStore; control: AssistantTaskService['control'] }
  domain(): string | undefined
  lang(): string
  readSession(key: string): string | undefined
  remember(key: string, sessionId: string | undefined): void
  active(sessionId: string): boolean
  submit(
    sessionId: string,
    input: AgentInput,
    expectedQuestion?: { taskId: string; revision: number; confirmationId: string },
    independent?: boolean,
  ): Promise<{ taskId: string; duplicate: boolean }>
  openHome(sessionId?: string): Promise<void>
  openSaved(
    sessionId: string,
    workspaceId: string,
    task: PetTaskRef,
    file: TaskTargetVersion,
  ): Promise<void>
}
type BoundFile = { id: string; name: string; path: string; attached: boolean }

export function petTaskPose(task: AssistantTaskView | undefined, work: PetPose): PetPose {
  if (!task) return 'idle'
  switch (task.state) {
    case 'waiting_user':
      return task.confirmation?.kind === 'clarification' ? 'reply' : 'wait'
    case 'paused':
    case 'pausing':
    case 'cancelling':
      return 'pause'
    case 'queued':
      return 'send'
    case 'waiting_device':
    case 'waiting_resource':
      return 'wait'
    case 'completed':
      return task.resolution?.taskId === task.id &&
        task.resolution.revision === task.revision &&
        task.resolution.pendingFiles.length
        ? 'error'
        : 'done'
    case 'interrupted':
    case 'failed':
      return 'error'
    case 'cancelled':
      return 'idle'
    case 'running':
      return work
    case 'verifying':
      return 'verify'
    default:
      return 'think'
  }
}

function fileKey(task: PetTaskRef, file: TaskTargetVersion) {
  return taskHash(['pet-result', task.id, task.revision, file.path, file.diskDigest])
}

export function projectPetTask(
  task: AssistantTaskView,
  permissions: ReturnType<Runtime['taskPermissions']>,
  targets: ReturnType<TaskStore['saveTargets']>,
): PetTask {
  const pending = task.state === 'waiting_user' ? task.confirmation : undefined
  const permission = pending?.kind === 'approval' ? permissions[0] : undefined
  const result =
    task.resolution?.taskId === task.id &&
    task.resolution.revision === task.revision &&
    task.resolution.state === task.state
      ? task.resolution
      : undefined
  return {
    id: task.id,
    attempt: task.budget.usedAttempts,
    state: task.state,
    revision: task.revision,
    ...(pending ? { waitingFor: pending.kind } : {}),
    savedCount: result?.savedFiles.length ?? 0,
    ...(pending?.kind === 'clarification'
      ? { question: { id: pending.id, text: pending.text } }
      : {}),
    ...(permission && pending
      ? {
          permission: {
            id: permission.id,
            confirmationId: pending.id,
            title: permission.title,
            detail: permission.description,
            allowRound: !!permission.allowRound,
            ...(permission.expiresAt ? { expiresAt: permission.expiresAt } : {}),
          },
        }
      : {}),
    saved: (result?.savedFiles ?? []).slice(0, 10).map((file) => {
      const name = basename(file)
      const exact = targets.filter((f) => basename(f.path) === name)
      const saved = exact.length === 1 ? exact[0]?.saved : undefined
      return { name, ...(saved ? { artifactId: fileKey(task, saved) } : {}) }
    }),
    pending: result?.pendingFiles.length ?? 0,
  }
}

function filesForDisplay(paths: readonly string[], old: BoundFile[], attached: boolean) {
  return paths.map((path) => ({
    id: old.find((file) => file.path === path)?.id ?? randomUUID(),
    name: basename(path),
    path,
    attached,
  }))
}

/** One ordinary, resumable Agent session per identity/workspace. No second model or memory store. */
export class PetConversationHost {
  private generation = 0
  private contextKey = ''
  private scope: string = randomUUID()
  private workspace = ''
  private workspaceId = ''
  private sessionId?: string
  private unsubscribe?: () => void
  private cursor = 0
  private summary?: PetReply
  private briefVersion = 0
  private files: BoundFile[] = []
  private parallelFiles: BoundFile[] = []
  private material?: Material
  private task?: AssistantTaskView
  private projected?: PetTask
  private work: PetPose = 'think'
  private operation = false
  private unavailable = false

  constructor(
    private readonly services: PetServices,
    private readonly changed: () => void,
  ) {}

  get boundSession() {
    return this.sessionId
  }
  get hasActiveTask() {
    return !!this.task && !TASK_TERMINAL_STATES.has(this.task.state)
  }
  get isUnavailable() {
    return this.unavailable
  }
  get workspaceIdentity() {
    return this.workspaceId
  }
  get token() {
    return this.scope
  }

  private releaseSession() {
    this.unsubscribe?.()
    this.unsubscribe = undefined
    this.sessionId = undefined
    this.cursor = 0
    this.summary = undefined
    this.briefVersion++
    this.files = []
    this.parallelFiles = []
    this.material = undefined
    this.task = undefined
    this.projected = undefined
    this.work = 'think'
    this.scope = randomUUID()
  }
  clear() {
    this.generation++
    this.releaseSession()
    this.contextKey = ''
    this.workspaceId = ''
    this.workspace = ''
    this.unavailable = false
  }

  private checkGeneration(generation: number) {
    if (generation !== this.generation) throw new Error('pet_context_changed')
  }

  private mergeSelection(paths: string[]) {
    this.files = [
      ...filesForDisplay(paths, this.files, true),
      ...this.files.filter((file) => !file.attached && !paths.includes(file.path)),
    ]
  }

  private async bind(id: string, generation: number) {
    const api = this.services.runtime()
    const session = await api.subscribeReady(id, (event) => {
      if (this.sessionId === id && generation === this.generation) this.onEvent(event)
    })
    if (generation !== this.generation) {
      session()
      throw new Error('pet_context_changed')
    }
    this.unsubscribe?.()
    this.unsubscribe = session
    this.sessionId = id
    const selected = await api.getContextSelection(id)
    this.checkGeneration(generation)
    this.mergeSelection(selected.filePaths)
    this.reloadTask()
    await this.readBrief()
  }

  private async readBrief() {
    const task = this.task
    const id = this.sessionId
    if (!id || !task || task.state !== 'completed' || this.projected?.pending) return
    const version = ++this.briefVersion
    // Never delay Office completion or fail the task if the compact view is unavailable.
    const reply = await this.services
      .runtime()
      .completedTaskReply(id, task.id, task.revision)
      .catch(() => undefined)
    if (
      this.briefVersion !== version ||
      id !== this.sessionId ||
      this.task?.id !== task.id ||
      this.task.revision !== task.revision ||
      this.task.state !== 'completed' ||
      !this.services.active(id)
    )
      return
    this.summary = petReply(
      typeof reply === 'string' ? reply : reply?.text,
      this.projected?.saved.map((file) => file.name),
      typeof reply === 'object' ? reply.summary : undefined,
      /^zh/i.test(this.services.lang()),
    )
    this.changed()
  }

  async connect() {
    let generation = this.generation
    try {
      const runtime = this.services.runtime()
      const workspace = await runtime.getWorkspace()
      this.checkGeneration(generation)
      if (!workspace) throw new Error('pet_no_workspace')
      const key = taskHash(['desktop-pet', this.services.domain() ?? '', workspace.id])
      if (this.contextKey === key && (!this.sessionId || this.services.active(this.sessionId))) {
        this.unavailable = false
        if (this.sessionId) {
          const selected = await runtime.getContextSelection(this.sessionId)
          this.checkGeneration(generation)
          this.mergeSelection(selected.filePaths)
        }
        return
      }
      this.clear()
      generation = this.generation
      this.contextKey = key
      this.workspace = workspace.name
      this.workspaceId = workspace.id
      const prior = this.services.readSession(key)
      if (prior && this.services.active(prior)) {
        const sessions = await runtime.listSessions(workspace.id)
        this.checkGeneration(generation)
        if (sessions.some((session) => session.id === prior)) await this.bind(prior, generation)
      }
    } catch (error) {
      if (
        generation !== this.generation ||
        (error instanceof Error && error.message === 'pet_context_changed')
      )
        return
      this.clear()
      this.unavailable = true
    } finally {
      this.changed()
    }
  }

  private async ensureSession() {
    if (this.sessionId) return this.sessionId
    const generation = this.generation
    const session = await this.services.runtime().createSession(this.workspaceId, {
      title: /^zh/i.test(this.services.lang()) ? '桌面大狗' : 'Desktop BigDog',
    })
    this.checkGeneration(generation)
    this.services.remember(this.contextKey, session.id)
    await this.bind(session.id, generation)
    this.checkGeneration(generation)
    return session.id
  }

  private onEvent(event: WorkspaceAgentEvent) {
    if (event.sequence !== undefined && event.sequence <= this.cursor) return
    this.cursor = event.sequence ?? this.cursor
    const previous = this.work
    if (event.type === 'tool.started') {
      this.work = /write|create|edit|save|format|insert|delete|generate|apply|update|export/i.test(
        event.tool?.name ?? '',
      )
        ? 'write'
        : 'read'
    } else if (event.type === 'file.read') this.work = 'read'
    else if (event.type === 'file.modified' || event.type === 'document.created')
      this.work = 'write'
    else if (event.type === 'assistant.message' || event.type === 'assistant.reasoning_summary') {
      if (event.role === 'user') {
        this.summary = undefined
        this.briefVersion++
      }
      this.work = 'think'
    } else if (event.type === 'agent.run.review') this.work = 'verify'
    if (previous !== this.work) this.changed()
    if (event.type === 'permission.requested') {
      // The runtime publishes the UI event immediately before installing its resolver.
      // The live task-bound resolver, never a replayed event, authorizes the decision.
      const generation = this.generation
      queueMicrotask(() => {
        if (generation !== this.generation || this.sessionId !== event.sessionId) return
        try {
          this.reloadTask()
        } catch {
          this.changed()
        }
      })
    } else if (
      event.type === 'permission.resolved' ||
      event.type === 'error' ||
      (event.type === 'agent.status' && event.status !== 'running')
    ) {
      this.reloadTask()
      if (
        event.type === 'agent.status' &&
        event.status === 'completed' &&
        (!event.resolution ||
          (event.resolution.taskId === this.task?.id &&
            event.resolution.revision === this.task.revision))
      )
        void this.readBrief()
    }
  }

  reloadTask() {
    if (!this.sessionId) return
    if (!this.services.active(this.sessionId)) {
      this.clear()
      this.changed()
      return
    }
    const t = this.services.tasks().store.currentForSession(this.sessionId)
    if (
      t?.id !== this.task?.id ||
      t?.revision !== this.task?.revision ||
      t?.state !== this.task?.state
    ) {
      this.summary = undefined
      this.briefVersion++
      if (t?.id !== this.task?.id || t?.budget.usedAttempts !== this.task?.budget.usedAttempts)
        this.work = 'think'
    }
    this.task = t
    const permissions =
      t?.state === 'waiting_user'
        ? this.services.runtime().taskPermissions(this.sessionId, t.id, true)
        : []
    const targets = t?.resolution?.savedFiles.length
      ? this.services.tasks().store.saveTargets(t.id)
      : []
    this.projected = t ? projectPetTask(t, permissions, targets) : undefined
    this.changed()
  }

  view(expanded = true): PetConversation {
    const task = this.projected
    // A closed pet gets no names, questions, conversation text or action handles.
    const compact = task && {
      id: task.id,
      revision: task.revision,
      attempt: task.attempt,
      state: task.state,
      waitingFor: task.waitingFor,
      saved: [],
      savedCount: task.savedCount,
      pending: task.pending,
    }
    return {
      scope: this.scope,
      workspace: expanded ? this.workspace : '',
      hasSession: !!this.sessionId,
      ...(expanded && this.summary
        ? { summary: this.summary.text, summaryKind: this.summary.kind }
        : {}),
      files: expanded ? this.files.map(({ id, name }) => ({ id, name })) : [],
      ...(expanded && this.parallelFiles.length
        ? { parallelFiles: this.parallelFiles.map(({ id, name }) => ({ id, name })) }
        : {}),
      ...(expanded && this.material ? { material: this.material.view } : {}),
      task: expanded ? task : compact,
      pose: petTaskPose(this.task, this.work),
      unavailable: this.unavailable,
    }
  }

  private assertCurrent(target: PetTaskRef, stoppingAttempt?: number) {
    const id = this.sessionId
    if (!id) throw new Error('pet_stale_task')
    const store = this.services.tasks().store
    store.assertVisible(target.id)
    const task = store.currentForSession(id)
    if (!task || task.sessionId !== id || task.id !== target.id) throw new Error('pet_stale_task')
    // A stop can overlap the queued -> preparing -> running transition. Never
    // carry it across retries, and never relax revision checks for approvals.
    if (task.revision !== target.revision) {
      const sameAttempt =
        stoppingAttempt === task.budget.usedAttempts ||
        (stoppingAttempt === 0 && task.budget.usedAttempts === 1 && target.revision === 0)
      if (
        !sameAttempt ||
        target.revision > task.revision ||
        !['preparing', 'running', 'verifying'].includes(task.state)
      )
        throw new Error('pet_stale_task')
    }
    return task
  }
  private async exclusive(scope: string, run: (generation: number) => Promise<void>) {
    if (this.operation) throw new Error('pet_busy')
    this.operation = true
    try {
      await this.connect()
      if (!this.contextKey || this.unavailable) throw new Error('pet_no_workspace')
      if (scope !== this.scope) throw new Error('pet_context_changed')
      this.reloadTask()
      if (scope !== this.scope) throw new Error('pet_context_changed')
      await run(this.generation)
    } finally {
      this.operation = false
      this.changed()
    }
  }

  prepareMaterial(scope: string, capture: () => Promise<Material> | Material) {
    return this.exclusive(scope, async (generation) => {
      const material = await capture()
      this.checkGeneration(generation)
      this.material = material
    })
  }

  addFiles(scope: string, paths: string[], independent = false) {
    return this.exclusive(scope, async (generation) => {
      if (this.hasActiveTask && !independent) throw new Error('pet_busy')
      const destination = independent ? this.parallelFiles : this.files
      const pathsToAdd = await Promise.all(
        paths.map(async (p) => {
          if (!isAbsolute(p)) throw new Error('pet_invalid_file')
          const full = await realpath(p)
          if (!(await stat(full)).isFile()) throw new Error('pet_invalid_file')
          return full
        }),
      )
      this.checkGeneration(generation)
      const added = [...new Set(pathsToAdd)].filter((p) => !destination.some((f) => f.path === p))
      if (added.length + destination.length > 16) throw new Error('pet_file_limit')
      destination.push(...filesForDisplay(added, destination, false))
    })
  }

  command(scope: string, action: PetCommand) {
    return this.exclusive(scope, async (generation) => {
      const runtime = this.services.runtime()
      const sessionId = this.sessionId
      const active = this.hasActiveTask
      switch (action.kind) {
        case 'clearMaterial':
          if (this.material?.view.id !== action.id) throw new Error('pet_source_changed')
          this.material = undefined
          return
        case 'new':
          if (active && this.task?.state !== 'interrupted' && this.task?.state !== 'paused')
            throw new Error('pet_busy')
          this.services.remember(this.contextKey, undefined)
          this.generation++
          this.releaseSession()
          return
        case 'openHome':
          return this.services.openHome(sessionId)
        case 'removeFile': {
          if (this.parallelFiles.some((f) => f.id === action.id)) {
            this.parallelFiles = this.parallelFiles.filter((f) => f.id !== action.id)
            return
          }
          if (active) throw new Error('pet_busy')
          const file = this.files.find((f) => f.id === action.id)
          if (!file) throw new Error('pet_stale_file')
          if (file.attached && sessionId) {
            const previous = await runtime.getContextSelection(sessionId)
            this.checkGeneration(generation)
            await runtime.setContextSelection(sessionId, {
              ...previous,
              filePaths: previous.filePaths.filter((p) => p !== file.path),
            })
            this.checkGeneration(generation)
          }
          this.files = this.files.filter((f) => f.id !== action.id)
          return
        }
        case 'send': {
          if (!action.text.trim()) throw new Error('pet_empty')
          const material = action.reply ? undefined : this.material
          if (action.materialId !== material?.view.id) throw new Error('pet_source_changed')
          if (action.independent) {
            if (action.reply) throw new Error('pet_stale_task')
            const requestId = taskHash(['pet-independent', this.contextKey, action.requestId])
            const prior = this.services.tasks().store.receiptForRequest(requestId)
            if (prior) {
              if (prior.request.input.text !== action.text) throw new Error('request_conflict')
              return
            }
            await material?.validate?.()
            this.checkGeneration(generation)
            const other = await runtime.createSession(this.workspaceId, {
              title: action.text.slice(0, 56),
            })
            this.checkGeneration(generation)
            if (other.id === sessionId || other.workspaceId !== this.workspaceId)
              throw new Error('pet_context_changed')
            const files = this.parallelFiles.slice()
            if (files.length) {
              const selected = await runtime.addContextFiles(
                other.id,
                files.map((f) => f.path),
              )
              if (!files.every((f) => selected.filePaths.includes(f.path)))
                throw new Error('pet_invalid_file')
            }
            this.checkGeneration(generation)
            const input: AgentInput = { text: action.text, requestId }
            if (material?.contextId) input.contextId = material.contextId
            if (files.length || material?.reference)
              input.references = [
                ...files.map((f) => ({ kind: 'file' as const, label: f.name, path: f.path })),
                ...(material?.reference ? [material.reference] : []),
              ]
            await this.services.submit(other.id, input, undefined, true)
            if (generation === this.generation) {
              this.parallelFiles = []
              this.material = undefined
            }
            return
          }
          if (this.parallelFiles.length && !action.reply) throw new Error('pet_separate_files')
          const id = await this.ensureSession()
          this.checkGeneration(generation)
          const requestId = taskHash(['desktop-pet', id, action.requestId])
          const accepted = this.services.tasks().store.receiptForRequest(requestId)
          if (accepted) {
            if (accepted.task.sessionId !== id || accepted.request.input.text !== action.text)
              throw new Error('request_conflict')
            return
          }
          if (action.reply) {
            const task = this.assertCurrent(action.reply)
            if (
              task.state !== 'waiting_user' ||
              task.confirmation?.kind !== 'clarification' ||
              task.confirmation.id !== action.reply.confirmationId
            )
              throw new Error('pet_stale_task')
          } else if (active) throw new Error('pet_busy')
          await material?.validate?.()
          this.checkGeneration(generation)
          const pending = this.files.filter((f) => !f.attached)
          if (pending.length) {
            const selected = await runtime.addContextFiles(
              id,
              pending.map((f) => f.path),
            )
            this.checkGeneration(generation)
            if (!pending.every((file) => selected.filePaths.includes(file.path)))
              throw new Error('pet_invalid_file')
            this.files = filesForDisplay(selected.filePaths, this.files, true)
          }
          const input: AgentInput = { text: action.text, requestId }
          if (material?.contextId) input.contextId = material.contextId
          if (this.files.length && !action.reply)
            input.references = this.files.map((f) => ({
              kind: 'file',
              label: f.name,
              path: f.path,
            }))
          if (material?.reference)
            input.references = [...(input.references ?? []), material.reference]
          this.checkGeneration(generation)
          await this.services.submit(
            id,
            input,
            action.reply
              ? {
                  taskId: action.reply.id,
                  revision: action.reply.revision,
                  confirmationId: action.reply.confirmationId,
                }
              : undefined,
          )
          if (generation === this.generation) {
            if (!action.reply) this.material = undefined
            this.reloadTask()
          }
          return
        }
        case 'permission': {
          const t = this.assertCurrent(action.target)
          const p = runtime
            .taskPermissions(t.sessionId, t.id, true)
            .find((item) => item.id === action.permissionId)
          if (
            t.state !== 'waiting_user' ||
            t.confirmation?.kind !== 'approval' ||
            t.confirmation.id !== action.target.confirmationId ||
            !p ||
            (action.decision === 'allow-round' && !p.allowRound)
          )
            throw new Error('pet_stale_task')
          runtime.resolveTaskPermission(
            t.sessionId,
            t.id,
            p.id,
            action.decision !== 'deny',
            action.decision === 'allow-round',
          )
          this.reloadTask()
          return
        }
        case 'resume':
        case 'cancel': {
          const task = this.assertCurrent(
            action.target,
            action.kind === 'cancel' ? action.attempt : undefined,
          )
          if (
            TASK_TERMINAL_STATES.has(task.state) ||
            (action.kind === 'resume' && task.state !== 'paused')
          )
            throw new Error('pet_stale_task')
          await this.services.tasks().control({
            taskId: task.id,
            expectedRevision: task.revision,
            requestId: randomUUID(),
            action: action.kind,
          })
          this.checkGeneration(generation)
          this.reloadTask()
          return
        }
        case 'artifact': {
          const task = this.assertCurrent(action.target)
          if (!this.projected?.saved.some((f) => f.artifactId === action.artifactId))
            throw new Error('pet_stale_task')
          const target = this.services
            .tasks()
            .store.saveTargets(task.id)
            .find((t) => t.saved && fileKey(task, t.saved) === action.artifactId)?.saved
          if (!target) throw new Error('pet_stale_file')
          return this.services.openSaved(task.sessionId, this.workspaceId, task, target)
        }
        default:
          throw new Error('pet_invalid_request')
      }
    })
  }
}

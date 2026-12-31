import { officeWorkflow } from '@genoffice/agent-core/office-workflows'
import { basename, extname, isAbsolute } from 'node:path'
import { saveWitness } from '@genoffice/electron-utils/save-witness'
import { randomUUID } from 'node:crypto'
import { isRoundWordEdit, isTaskBudgetError, sessionBudget } from '@genoffice/agent-core'
import type {
  AgentSessionSnapshot,
  AgentTaskExecution,
  AgentToolCall,
  TaskExecutionEnd,
  TaskResolution,
  TaskStartInput,
  TaskToolPermit,
  ToolExecution,
} from '@genoffice/agent-core'
import type { AgentRunFileChange, AgentRunReview } from '../../shared/workspace-agent-api'
import {
  TASK_TERMINAL_STATES,
  type AssistantTaskAnswer,
  type AssistantTaskControl,
  type AssistantTaskRequest,
  type AssistantTaskView,
  type TaskTargetVersion,
} from '../../shared/assistant-task-api'
import { AssistantTaskStore, taskHash, type TaskLease, type TaskStepStart } from './assistant-store'
import {
  observeTaskDocument,
  observedEffect,
  verifiedWordSave,
  nextRoundVersion,
  roundAfterWordSave,
  sameTaskTarget,
  taskFileChanges,
  mergeTaskFileChange,
  type DocumentObservation,
} from './document-observation'
import { portableResult } from '../workspace-agent/portable-results'
import { taskFailureReason } from './failure-reason'
import { DeliveryReview } from './delivery'
import { currentOfficeCore } from '@genoffice/office-core'
import { taskDispatch, taskToolEffect } from './tool-outcome'
import {
  checkEffectReadback,
  readbackFor,
  imagePlacementProof,
  type EffectReadback,
} from './effect-readback'

export interface TaskExecutorBinding {
  trackReceiptMetrics?: boolean
  /** Resolves targets through the original device/editor authority, never a renderer path override. */
  observe(call?: AgentToolCall): Promise<DocumentObservation[]>
  inspectTarget(target: TaskTargetVersion): Promise<DocumentObservation>
  classify(call: AgentToolCall): TaskStepStart['recovery']
  alive(): boolean
  stop(): void
  approveEach(): boolean
  review?(result: TaskExecutionEnd): Promise<AgentRunReview | null>
}
interface Active {
  lease: TaskLease
  binding: TaskExecutorBinding
  request: AssistantTaskRequest
  startedAt: string
  execution: AgentTaskExecution
  lastHeartbeat: number
}
const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms))
function stableInput(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(stableInput)
  if (value && typeof value === 'object')
    return Object.fromEntries(
      Object.entries(value)
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([key, item]) => [key, stableInput(item)]),
    )
  return value
}
const cliImage = (call: AgentToolCall) =>
  ['run_cli', 'run_genoffice'].includes(call.name) &&
  Array.isArray(call.input.args) &&
  call.input.args[0] === 'image'
const operation = (call: AgentToolCall) => {
  // Placement size/anchor/alt text can be repaired using the same generated asset.
  const input =
    call.name === 'generate_image'
      ? Object.fromEntries(
          Object.entries(call.input).filter(
            ([key]) =>
              [
                'prompt',
                'model',
                'size',
                'imageSize',
                'aspectRatio',
                'aspect_ratio',
                'referenceImageUrls',
                'transparentBackground',
                'variation',
              ].includes(key) && !(key === 'variation' && call.input.variation === 1),
          ),
        )
      : call.input
  return taskHash([call.name, stableInput(input)])
}
const targets = (items: DocumentObservation[]) =>
  items.map((item) => item.version).sort((a, b) => a.path.localeCompare(b.path))

/** The local scheduler owns durable attempts; a panel is only an executor/client. */
export class AssistantTaskService {
  readonly bootId = randomUUID()
  // A task can still ask its editor for evidence after the visible change.
  get hasRunningTasks(): boolean {
    return this.active.size > 0 || this.workspacePromises.size > 0
  }

  private readonly active = new Map<string, Active>()
  private readonly waitingFiles = new Set<string>()
  private readonly workspacePromises = new Set<string>()
  private readonly workspaceOwners = new Set<string>()
  private timer?: ReturnType<typeof setInterval>
  private pumping = false
  private nextReadback = 0
  private probingReadbacks = false
  private closed = false
  constructor(
    readonly store: AssistantTaskStore,
    private readonly options: {
      isActiveSession(id: string): boolean
      providerRevision(entry: AssistantTaskRequest['entry']): string
      workspace(
        request: AssistantTaskRequest,
        task: AssistantTaskView,
      ): Promise<{
        binding: TaskExecutorBinding
        run(execution: AgentTaskExecution): Promise<void>
      }>
      saveReview(sessionId: string, review: AgentRunReview): Promise<void>
      renderWordPages?(doc: DocumentObservation, signal?: AbortSignal): Promise<number>
      memoryContext?(request: AssistantTaskRequest): Promise<string>
      inspectReviewed?(
        request: AssistantTaskRequest,
        target: TaskTargetVersion,
      ): Promise<DocumentObservation>
    },
  ) {
    store.startBoot(this.bootId)
  }

  start(): void {
    if (this.timer || this.closed) return
    this.timer = setInterval(() => {
      this.tick()
      void this.pump().catch(() => {})
    }, 350)
    this.timer.unref?.()
    void this.pump().catch(() => {})
  }
  close(): void {
    this.closed = true
    if (this.timer) clearInterval(this.timer)
    for (const entry of this.active.values()) entry.binding.stop()
  }
  private tick(): void {
    const stamp = Date.now()
    for (const [id, entry] of this.active) {
      if (!entry.binding.alive()) {
        try {
          this.store.finish(entry.lease, { state: 'failed', reason: 'executor_lost' })
        } catch {
          /* stale attempts never regain authority */
        }
        this.active.delete(id)
        continue
      }
      if (stamp - entry.lastHeartbeat < 1_000) continue
      entry.lastHeartbeat = stamp
      try {
        const status = this.store.heartbeat(entry.lease)
        if (status.exhausted || status.pendingControl) entry.binding.stop()
      } catch {
        entry.binding.stop()
      }
    }
  }
  submit(request: AssistantTaskRequest): { task: AssistantTaskView; duplicate: boolean } {
    if (this.closed || !this.options.isActiveSession(request.sessionId))
      throw new Error('task_session_inactive')
    const receipt = this.store.accept({
      ...request,
      providerRevision: request.providerRevision ?? this.options.providerRevision(request.entry),
    })
    this.start()
    void this.pump().catch(() => {})
    return receipt
  }
  async wait(id: string, signal?: AbortSignal): Promise<AssistantTaskView> {
    while (!this.closed) {
      signal?.throwIfAborted()
      const value = this.store.get(id)
      if (
        TASK_TERMINAL_STATES.has(value.state) ||
        value.state === 'paused' ||
        value.state === 'interrupted' ||
        (value.state === 'waiting_user' && value.confirmation?.kind === 'clarification')
      )
        return value
      await sleep(75)
    }
    return this.store.get(id)
  }
  async control(input: AssistantTaskControl): Promise<AssistantTaskView> {
    const task = this.store.get(input.taskId)
    if (['resume', 'retry'].includes(input.action) && !this.options.isActiveSession(task.sessionId))
      throw new Error('task_session_inactive')
    let checked: TaskTargetVersion[] | undefined
    if (
      input.action === 'reconcile' &&
      input.reviewed &&
      this.options.inspectReviewed &&
      !this.active.has(task.id)
    ) {
      const request = this.store.request(task.id),
        before = this.store.reconciliationTargets(task.id)
      checked = []
      for (const item of before)
        checked.push((await this.options.inspectReviewed(request, item)).version)
    }
    const result = this.store.control(input, checked)
    if (result.pendingControl) this.active.get(result.id)?.binding.stop()
    void this.pump().catch(() => {})
    return result
  }
  async stopSession(sessionId: string): Promise<void> {
    for (const { id } of this.store.forSession(sessionId)) {
      const task = this.store.get(id)
      if (TASK_TERMINAL_STATES.has(task.state)) continue
      const controlled = await this.control({
        taskId: task.id,
        requestId: randomUUID(),
        expectedRevision: task.revision,
        action: 'cancel',
      })
      const outcome = TASK_TERMINAL_STATES.has(controlled.state)
        ? controlled
        : await this.wait(task.id, AbortSignal.timeout(10_000))
      // The executor has stopped. Keep its uncertain receipt and resource guard
      // through a reversible archive or cancellation. Purging checks them separately.
      const stoppedWithReceiptPending =
        outcome.state === 'interrupted' &&
        outcome.pendingControl === 'cancel' &&
        outcome.reason === 'outcome_unknown'
      if (!TASK_TERMINAL_STATES.has(outcome.state) && !stoppedWithReceiptPending)
        throw new Error('task_stopping')
    }
  }
  answer(
    input: AssistantTaskAnswer,
    dispatch = true,
    replyInput?: AssistantTaskRequest['input'],
  ): { task: AssistantTaskView; duplicate: boolean } {
    if (!this.options.isActiveSession(this.store.get(input.taskId).sessionId))
      throw new Error('task_session_inactive')
    const result = this.store.answer(input, replyInput)
    if (dispatch) void this.pump().catch(() => {})
    return result
  }
  evidence(id: string) {
    const task = this.store.get(id),
      entries = this.store.evidence(id) as Array<{ change?: AgentRunFileChange }>
    const changes = entries.flatMap((item) => (item.change ? [item.change] : []))
    if (!changes.length) return []
    return [
      portableResult({
        id,
        startedAt: new Date(task.createdAt).toISOString(),
        completedAt: new Date(task.updatedAt).toISOString(),
        state: 'completed',
        outcome: task.state === 'completed' ? 'completed' : 'partial',
        changes,
        undoable: false,
      }),
    ]
  }
  private async checkContext(
    request: AssistantTaskRequest,
    id: string,
    binding: TaskExecutorBinding,
  ): Promise<void> {
    if (!this.options.isActiveSession(request.sessionId) || !binding.alive())
      throw new Error('task_session_inactive')
    if (
      request.providerRevision &&
      request.providerRevision !== this.options.providerRevision(request.entry)
    )
      throw new Error('task_provider_changed')
    const known = this.store.plan(id).lastTargets
    for (const expected of known?.length ? known : request.document ? [request.document] : []) {
      const observed = await binding.inspectTarget(expected)
      if (!sameTaskTarget(expected, observed.version))
        throw new Error(
          expected.dirty && expected.editorIdentity !== observed.version.editorIdentity
            ? 'task_unsaved_context_unavailable'
            : 'task_context_changed',
        )
    }
  }
  private async pump(): Promise<void> {
    if (this.pumping || this.closed) return
    this.pumping = true
    try {
      if (
        this.options.inspectReviewed &&
        !this.probingReadbacks &&
        Date.now() >= this.nextReadback
      ) {
        this.nextReadback = Date.now() + 60_000
        this.probingReadbacks = true
        void this.recoverInterrupted()
          .catch(() => {})
          .finally(() => {
            this.probingReadbacks = false
          })
      }
      for (const task of this.store.queued()) {
        if (this.closed) break
        const input = {
          sessionActive: this.options.isActiveSession(task.sessionId),
          fileEntry: task.entry === 'file',
          waitingFile: this.waitingFiles.has(task.id),
          running: this.workspacePromises.has(task.id),
          sessionBusy: this.workspaceOwners.has(task.sessionId),
        }
        const action = taskDispatch(input)
        currentOfficeCore()?.compare({ kind: 'schedule', input }, action)
        if (action === 'wait_session')
          this.store.wait(task.id, 'waiting_resource', 'session_inactive')
        if (action === 'wait_editor')
          this.store.wait(task.id, 'waiting_device', 'open_editor_to_continue')
        if (action !== 'claim') continue
        const lease = this.store.claim(task.id, this.bootId)
        if (!lease) continue
        this.workspacePromises.add(task.id)
        this.workspaceOwners.add(task.sessionId)
        void this.runWorkspace(task, lease).finally(() => {
          this.workspacePromises.delete(task.id)
          this.workspaceOwners.delete(task.sessionId)
          void this.pump().catch(() => {})
        })
      }
    } finally {
      this.pumping = false
    }
  }
  private async recoverInterrupted() {
    for (const owner of this.store.inactiveReadbacks()) {
      if (this.closed) return
      const request = this.store.request(owner.taskId)
      if (!this.options.isActiveSession(request.sessionId)) continue
      await this.inspectUnknown(owner, (target) => this.options.inspectReviewed!(request, target))
    }
  }
  /** Use the original file observer before presenting an unresolved write in another surface. */
  async refreshInterruptedTask(taskId: string): Promise<AssistantTaskView> {
    const task = this.store.get(taskId)
    if (
      task.state !== 'interrupted' ||
      task.reason !== 'outcome_unknown' ||
      !this.options.inspectReviewed
    )
      return task
    const request = this.store.request(taskId)
    if (!this.options.isActiveSession(request.sessionId)) return task
    await this.inspectUnknown({ taskId, revision: task.revision }, (target) =>
      this.options.inspectReviewed!(request, target),
    )
    return this.store.get(taskId)
  }
  private async inspectUnknown(
    owner: TaskLease | { taskId: string; revision: number },
    inspect: TaskExecutorBinding['inspectTarget'],
  ) {
    const unresolved: string[] = []
    for (const step of this.store.unresolvedSteps(owner.taskId)) {
      const target = step.targets[0]
      if (
        (step.recovery === 'verify_effect' || step.proof.kind === 'image-placement') &&
        step.proof.kind &&
        target &&
        step.targets.length === 1
      ) {
        const current = await inspect(target).catch(() => undefined)
        const effect =
          current &&
          (await checkEffectReadback(step.proof as EffectReadback, target, current).catch(
            () => undefined,
          ))
        if (this.closed) break
        if (effect && current) {
          this.store.confirmReadback(owner, step.id, effect, current.version)
          continue
        }
      }
      unresolved.push(
        target ? step.label + ' (' + target.path.split(/[\\/]/).at(-1) + ')' : step.label,
      )
    }
    return unresolved
  }
  private async runWorkspace(task: AssistantTaskView, lease: TaskLease): Promise<void> {
    try {
      const request = this.store.request(task.id)
      const { binding, run } = await this.options.workspace(request, task)
      const execution = this.makeExecution(lease, request, binding)
      await run(execution)
      if (this.active.has(task.id))
        await execution.finish(
          { state: 'failed', error: 'task_executor_ended' },
          this.emptySnapshot(),
        )
    } catch (error) {
      this.active.delete(task.id)
      try {
        this.store.finish(lease, { state: 'failed', reason: this.reason(error) })
      } catch {
        /* terminal or stale */
      }
    }
  }
  private emptySnapshot(): AgentSessionSnapshot {
    return {
      version: 1,
      messages: [],
      phase: 'error',
      updatedAt: new Date().toISOString(),
      budget: { ...sessionBudget(true), compaction: false },
    }
  }
  private reason(error: unknown): string {
    return taskFailureReason(error)
  }

  async beginFile(
    request: AssistantTaskRequest,
    binding: TaskExecutorBinding,
    input: TaskStartInput,
    resumeId?: string,
    signal?: AbortSignal,
  ): Promise<{
    taskId: string
    execution: AgentTaskExecution
    checkpoint?: AgentSessionSnapshot
    remainingMs: number
    memoryContext?: string
  }> {
    let task: AssistantTaskView
    if (resumeId) {
      task = this.store.get(resumeId)
      if (
        task.sessionId !== request.sessionId ||
        task.entry !== 'file' ||
        !['queued', 'waiting_device', 'waiting_resource'].includes(task.state) ||
        !this.store.plan(task.id).resumeRequested
      )
        throw new Error('task_cannot_resume')
      request = this.store.request(task.id)
    } else {
      const accepted = this.store.accept(
        { ...request, providerRevision: this.options.providerRevision('file') },
        { maxActiveMs: input.budget.runTimeoutMs, maxModelTurns: input.budget.maxTurns },
      )
      task = accepted.task
      if (
        accepted.duplicate &&
        !['queued', 'waiting_device', 'waiting_resource'].includes(task.state)
      )
        throw new Error('task_already_accepted')
    }
    this.start()
    const id = task.id
    if (this.waitingFiles.has(id)) throw new Error('task_already_accepted')
    this.waitingFiles.add(id)
    try {
      while (!this.closed && binding.alive() && !signal?.aborted) {
        const lease = this.store.claim(id, this.bootId)
        if (lease) {
          const execution = this.makeExecution(lease, request, binding)
          try {
            const start = await execution.start(input, signal ?? new AbortController().signal)
            if (!start) throw new Error('task_stopping')
            return {
              taskId: id,
              execution,
              checkpoint: start.checkpoint,
              remainingMs: start.remainingMs,
              memoryContext: start.memoryContext,
            }
          } catch (error) {
            this.active.delete(id)
            this.store.finish(lease, { state: 'failed', reason: this.reason(error) })
            throw error
          }
        }
        const current = this.store.get(id)
        if (
          TASK_TERMINAL_STATES.has(current.state) ||
          current.state === 'paused' ||
          current.state === 'interrupted'
        )
          throw new Error(
            current.reason && isTaskBudgetError(current.reason) ? current.reason : 'task_stopping',
          )
        await sleep(90)
      }
      const current = this.store.get(id)
      if (signal?.aborted && !TASK_TERMINAL_STATES.has(current.state))
        this.store.control({
          taskId: id,
          requestId: randomUUID(),
          expectedRevision: current.revision,
          action: 'cancel',
        })
      else this.store.wait(id, 'waiting_device', 'open_editor_to_continue')
      throw new Error('task_editor_unavailable')
    } finally {
      this.waitingFiles.delete(id)
    }
  }

  private makeExecution(
    lease: TaskLease,
    request: AssistantTaskRequest,
    binding: TaskExecutorBinding,
  ): AgentTaskExecution {
    const id = lease.taskId,
      before = new Map<
        string,
        {
          values: DocumentObservation[]
          call: AgentToolCall
          recovery: TaskStepStart['recovery']
          startedAt: number
          toolClock?: number
        }
      >()
    const confirmations = new Map<
      string,
      { id: string; digest: string; head?: TaskTargetVersion }
    >()
    let roundHead: TaskTargetVersion | undefined
    const authorizedHeads = new Map<string, TaskTargetVersion>()
    const fileChanges = new Map<string, AgentRunFileChange>()
    const startedAt = new Date().toISOString()
    const delivery = new DeliveryReview(
      request.input.text,
      this.store.plan(id).delivery,
      request.entry === 'workspace' ? true : (request.document?.type ?? false),
    )
    let deliveryIssues: string[] = []
    let deliverySignal: AbortSignal | undefined
    const checkDelivery = async () => {
      deliveryIssues = await delivery
        .check(
          binding.inspectTarget,
          this.options.renderWordPages &&
            ((doc) => this.options.renderWordPages!(doc, deliverySignal)),
          !!this.store.unfulfilledOperation(id),
        )
        .catch(() => [
          request.input.text.match(/[\u3400-\u9fff]/u)
            ? '需要重新读取本轮文件以核对交付要求。'
            : 'Read the current deliverables again to verify the brief.',
        ])
      return deliveryIssues
    }
    const verifyFiles = async () => {
      const savedFiles: string[] = [],
        pendingFiles: string[] = []
      const receipts = this.store.saveTargets(id)
      for (const item of receipts) {
        const current =
          item.saved && (await binding.inspectTarget(item.saved).catch(() => undefined))
        const verified =
          item.saved &&
          current &&
          !current.version.dirty &&
          sameTaskTarget(item.saved, current.version)
        const name = basename(item.path).slice(0, 256)
        if (verified) savedFiles.push(name)
        else pendingFiles.push(name)
      }
      return { savedFiles, pendingFiles }
    }
    const checkSaved = async (): Promise<boolean | undefined> => {
      if (request.requiredResult !== 'saved_artifact') return undefined
      const files = await verifyFiles()
      return files.savedFiles.length > 0 && !files.pendingFiles.length
    }
    const inspectUnknown = () => this.inspectUnknown(lease, binding.inspectTarget)
    let finishing: Promise<TaskResolution> | undefined
    const execution: AgentTaskExecution = {
      taskId: id,
      supportsClarification: true,
      checkSaved,
      checkGoal: (call) => delivery.checkGoal(call),
      goalContext: () => delivery.memory(),
      recordGeneratedImage: async (permit, asset) => {
        const started = before.get(permit.stepId),
          doc = started?.values[0]
        if (started?.call.name !== 'generate_image' || !doc)
          throw new Error('task_step_unavailable')
        const places = ['docx', 'md', 'html'].includes(doc.version.type ?? '')
        this.store.recordGeneratedImage(
          lease,
          permit.stepId,
          asset,
          places ? imagePlacementProof(doc, asset) : undefined,
        )
      },
      checkDelivery: async () => {
        const pending = await inspectUnknown()
        const issues = await checkDelivery()
        if (pending.length)
          issues.unshift(
            /[\u3400-\u9fff]/u.test(request.input.text)
              ? '以下操作尚无可确认的回执，请先回读，继续其余工作，勿重复执行：' +
                  [...new Set(pending)].join('、')
              : 'Effects still unconfirmed. Inspect the affected resource, continue other work and do not replay: ' +
                  [...new Set(pending)].join(', '),
          )
        return issues
      },
      pendingWordParts: async () =>
        Object.keys(this.store.plan(id).pendingWordParts ?? {}).map((key) =>
          (JSON.parse(key) as string[]).filter(Boolean).join(' · '),
        ),
      start: async (input, signal) => {
        deliverySignal = signal
        signal.throwIfAborted()
        await this.checkContext(request, id, binding)
        const memoryContext = [
          request.entry === 'file' ? await this.options.memoryContext?.(request) : undefined,
          request.entry === 'file' ? delivery.memory() : '',
          this.store.recoveryContext(lease),
        ]
          .filter(Boolean)
          .join('\n\n')
        signal.throwIfAborted()
        return {
          id,
          ...this.store.begin(lease, input.snapshot, delivery.state),
          ...(memoryContext ? { memoryContext } : {}),
        }
      },
      reserveModel: async (snapshot, signal) => {
        signal.throwIfAborted()
        if (!binding.alive()) throw new Error('task_editor_unavailable')
        await inspectUnknown()
        return this.store.reserveModel(lease, snapshot)
      },
      reserveAuxiliaryModel: async (signal) => {
        signal?.throwIfAborted()
        return this.store.reserveModel(lease)
      },
      usage: async (modelCallId, usage) => this.store.usage(lease, modelCallId, usage),
      ...(binding.trackReceiptMetrics
        ? {
            modelElapsed: async (callId: string, ms: number) =>
              this.store.recordModelElapsed(lease, callId, ms),
          }
        : {}),
      beforeApproval: async (call, required, parentCall) => {
        if (request.entry === 'file') {
          const mismatch = await delivery.checkEditorCall(call, () => binding.observe(call))
          if (mismatch) return { mismatch }
        }
        if (call.name === 'generate_image' && this.store.reusableGeneration(id, operation(call)))
          return { covered: true }
        if (binding.classify(call) === 'repeat_read' || (!required && !binding.approveEach()))
          return
        const digest = operation(call),
          observed = targets(await binding.observe(call))
        await inspectUnknown()
        this.store.assertResourceAvailable({
          digest,
          imageRequest: cliImage(call),
          label: call.name,
          recovery: binding.classify(call),
          targets: observed,
        })
        const head =
          request.entry === 'file' &&
          observed.length === 1 &&
          observed[0]?.type === 'docx' &&
          isRoundWordEdit(call) &&
          observed[0].complete &&
          observed[0].exists &&
          observed[0].diskDigest
            ? observed[0]
            : undefined
        if (head && roundHead && sameTaskTarget(roundHead, head)) {
          authorizedHeads.set(call.id, head)
          return { covered: true }
        }
        roundHead = undefined
        const confirmation = this.store.requestDecision(
          lease,
          digest,
          observed,
          call.name,
          'approval',
          parentCall ? operation(parentCall) : digest,
        )
        confirmations.set(call.id, { id: confirmation, digest, ...(head ? { head } : {}) })
        if (head && call.name !== 'save_document')
          return { round: { path: head.path, baseVersion: head.modelDigest ?? head.diskDigest! } }
      },
      afterApproval: async (call, allowed, round) => {
        const decision = confirmations.get(call.id)
        if (!decision) return
        confirmations.delete(call.id)
        if (allowed) {
          while (!this.store.acquireAfterDecision(lease)) {
            if (this.closed || !binding.alive()) throw new Error('task_editor_unavailable')
            await sleep(90)
          }
        } else if (this.store.get(id).state === 'waiting_user') {
          while (!this.store.acquireAfterDecision(lease)) {
            if (this.closed || !binding.alive()) throw new Error('task_editor_unavailable')
            await sleep(90)
          }
        }
        const current = allowed ? targets(await binding.observe(call)) : []
        const accepted = this.store.answerDecision(
          lease,
          decision.id,
          decision.digest,
          allowed,
          current,
        )
        if (allowed && !accepted) throw new Error('task_confirmation_stale')
        if (accepted && decision.head) authorizedHeads.set(call.id, decision.head)
        if (accepted && round && decision.head && call.name !== 'save_document')
          roundHead = decision.head
      },
      prepareTool: async (call, signal) => {
        signal.throwIfAborted()
        if (lease.deferredOffice) {
          while (!this.store.acquireForTool(lease)) {
            if (this.closed || !binding.alive()) throw new Error('task_editor_unavailable')
            await sleep(120)
            signal.throwIfAborted()
          }
        }
        if (!binding.alive() || !this.options.isActiveSession(request.sessionId))
          throw new Error('task_session_inactive')
        const recovery = binding.classify(call)
        if (call.name === 'generate_image' && this.store.reusableGeneration(id, operation(call)))
          return this.store.prepareStep(lease, {
            digest: operation(call),
            label: call.name,
            recovery,
            targets: [],
          })
        if (recovery !== 'repeat_read') await inspectUnknown()
        const values = recovery === 'repeat_read' ? [] : await binding.observe(call)
        // Revalidate only previously observed targets involved in this step.
        const known =
          this.store.plan(id).lastTargets ?? (request.document ? [request.document] : [])
        const approved = authorizedHeads.get(call.id)
        authorizedHeads.delete(call.id)
        for (const item of values) {
          const expected =
            approved?.path === item.version.path
              ? approved
              : known.find((value) => value.path === item.version.path)
          if (expected && !sameTaskTarget(expected, item.version))
            throw new Error('task_context_changed')
        }
        signal.throwIfAborted()
        const permit = this.store.prepareStep(lease, {
          ...(binding.trackReceiptMetrics ? { callId: call.id } : {}),
          digest: operation(call),
          label: call.name,
          recovery,
          ...(recovery === 'verify_effect' ? { readback: readbackFor(call, values) } : {}),
          imageRequest: cliImage(call),
          targets: targets(values),
        })
        if (!permit.reused)
          before.set(permit.stepId, {
            values,
            call,
            recovery,
            startedAt: Date.now(),
            ...(binding.trackReceiptMetrics ? { toolClock: performance.now() } : {}),
          })
        return permit
      },
      finishTool: async (permit: TaskToolPermit, result: ToolExecution, snapshot) => {
        if (permit.reused) {
          this.store.checkpointReused(lease, permit.stepId, snapshot)
          return
        }
        const started = before.get(permit.stepId)
        if (!started) throw new Error('task_step_unavailable')
        before.delete(permit.stepId)
        let after: DocumentObservation[] = [],
          observed = true
        if (started.recovery !== 'repeat_read') {
          try {
            after = await binding.observe(started.call)
          } catch {
            observed = false
          }
        }
        // A copy operation never edits the tab that launched it. Only accept paths with a
        // fresh writer witness, then independently observe the promoted files on disk.
        if (officeWorkflow(started.call.name)) {
          started.values = []
          after = []
          observed = true
          for (const { path, sha256 } of result.savedCopies ?? []) {
            if (!isAbsolute(path)) continue
            const witness = saveWitness(path)
            if (!witness?.complete || witness.at < started.startedAt || witness.sha256 !== sha256)
              continue
            const type = extname(path).slice(1).toLowerCase()
            if (type !== 'docx' && type !== 'pptx' && type !== 'xlsx' && type !== 'pdf') continue
            const created = await observeTaskDocument({ path, type }).catch(() => undefined)
            if (!created?.version.complete || created.version.diskDigest !== sha256) continue
            created.version.generatedFile = true
            after.push(created)
          }
        }
        if (
          started.call.name === 'create_document' &&
          result.savedFile &&
          isAbsolute(result.savedFile.path)
        ) {
          const { path, sha256 } = result.savedFile
          const witness = saveWitness(path)
          const type = extname(path).slice(1).toLowerCase()
          if (
            witness?.complete &&
            witness.at >= started.startedAt &&
            witness.sha256 === sha256 &&
            (type === 'docx' || type === 'pdf' || type === 'html' || type === 'md')
          ) {
            const created = await observeTaskDocument({ path, type }).catch(() => undefined)
            if (created?.version.complete && created.version.diskDigest === sha256) {
              created.version.generatedFile = true
              started.values = []
              after = [created]
              observed = true
            }
          }
        }
        if (roundHead && started.recovery !== 'repeat_read') {
          const previous = started.values[0]?.version,
            next = after[0]?.version
          roundHead =
            (!result.isError || result.effect === 'not_applied') &&
            previous &&
            isRoundWordEdit(started.call) &&
            sameTaskTarget(roundHead, previous) &&
            (result.effect !== 'not_applied' || (next && sameTaskTarget(previous, next))) &&
            (started.call.name !== 'write_document' || result.exclusiveWordDraft === true)
              ? started.call.name === 'save_document' && after[0] && !result.isError
                ? roundAfterWordSave(previous, after[0])
                : nextRoundVersion(previous, next)
              : undefined
        }
        const changed = observed && observedEffect(started.values, after)
        const complete =
          observed && after.length > 0 && after.every((item) => item.version.complete)
        const effect = taskToolEffect(started.recovery, result, changed, complete)
        currentOfficeCore()?.compare(
          {
            kind: 'effect',
            input: {
              recovery: started.recovery,
              denied: !!result.denied,
              isError: !!result.isError,
              mutated: result.mutated,
              effect: result.effect,
              externalEffect: result.externalEffect,
              changed,
              complete,
            },
          },
          effect,
        )
        const externalImageOnly =
          started.call.name === 'generate_image' && result.effect === 'not_applied'
        const changes =
          !externalImageOnly && changed && effect === 'applied'
            ? await taskFileChanges(started.values, after).catch(() => [])
            : []
        for (const change of changes) {
          change.tools = [started.call.name]
          mergeTaskFileChange(fileChanges, change)
        }
        const source = !result.isError && delivery.wantsSource(started.call)
        const track = source || (effect === 'applied' && observed && !externalImageOnly)
        const readTracked = !result.isError && delivery.recordRead(started.call, result.output)
        const tracked =
          track &&
          (await delivery.record(
            started.call,
            started.values,
            source ? await binding.observe(started.call).catch(() => []) : after,
            source,
          ))
        this.store.finishStep(
          lease,
          permit.stepId,
          {
            result,
            effect,
            targets: targets(after),
            ...(started.toolClock !== undefined
              ? { toolMs: Math.max(0, Math.round(performance.now() - started.toolClock)) }
              : {}),
            ...(tracked || readTracked ? { delivery: delivery.state } : {}),
            ...(after.some((item) => item.version.type === 'docx')
              ? {
                  wordSaveVerified: after.every(
                    (item) =>
                      item.version.type !== 'docx' ||
                      verifiedWordSave(
                        started.values.find(
                          (previous) =>
                            previous.version.path === item.version.path ||
                            (!!previous.version.editorIdentity &&
                              previous.version.editorIdentity === item.version.editorIdentity),
                        ),
                        item,
                      ),
                  ),
                }
              : {}),
            evidence: changes.flatMap((change) =>
              change.evidence ? [{ id: change.evidence.id, change }] : [],
            ),
          },
          snapshot,
        )
      },
      finish: (result, snapshot) =>
        (finishing ??= (async () => {
          try {
            let review = await binding.review?.(result)
            if (request.entry === 'file' || !review || lease.epoch > 1) {
              const recorded = this.store.evidence(id) as Array<{ change?: AgentRunFileChange }>
              const accumulated = new Map<string, AgentRunFileChange>()
              for (const item of recorded)
                if (item.change) mergeTaskFileChange(accumulated, item.change)
              if (!accumulated.size)
                for (const item of fileChanges.values()) mergeTaskFileChange(accumulated, item)
              const changes = [...accumulated.values()]
              if (changes.length)
                review = {
                  id,
                  state: 'completed',
                  startedAt,
                  completedAt: new Date().toISOString(),
                  changes,
                  undoable: false,
                  outcome:
                    result.state === 'cancelled'
                      ? 'cancelled'
                      : result.state === 'failed' || result.state === 'waiting_user'
                        ? 'partial'
                        : changes.some((change) => change.evidence?.verification !== 'passed')
                          ? 'partial'
                          : 'completed',
                  evidenceStored: true,
                }
            }
            const changes = review?.changes ?? [...fileChanges.values()]
            const files = await verifyFiles()
            const saved = files.savedFiles.length > 0 && !files.pendingFiles.length
            const edited = changes.some(
              (change) =>
                change.evidence?.effect === 'changed' && change.evidence.verification === 'passed',
            )
            const unfulfilled =
              result.state === 'completed' ? this.store.unfulfilledOperation(id) : undefined
            // A committed Bot preference is stored in SQLite, not a document.
            // Keep checking every separate file claim and explicit file requirement.
            const answer = result.text ?? ''
            const saveClaims =
              /(?:偏好|记忆|preference|memory)/iu.test(answer) &&
              this.store
                .get(id)
                .steps.some(
                  (step) =>
                    step.label === 'bot.remember' &&
                    step.state === 'verified' &&
                    step.effect === 'applied',
                )
                ? answer.replace(
                    /已(?:经)?(?:成功)?保存了?(?:你[的]?|您[的]?|此|这[一条项]*)?(?:的)?(?:工作区)?(?:偏好(?:设置)?|记忆)(?=$|[ \n，。！,.:：])|\bI(?:'ve| have)? saved (?:your |this |the )?(?:workspace )?(?:preferences?|memory)\b(?!\s+(?:file|document))/giu,
                    '',
                  )
                : answer
            const claimsSave =
              request.entry === 'workspace' &&
              /(?:^|[，。！\s])(?:我|文件|文档|报告|结果)?已(?:经)?(?:成功)?(?:保存|另存为|存盘)|\b(?:I(?:'ve| have)? saved|(?:file|document|report) (?:was|has been) saved)\b/iu.test(
                saveClaims,
              )
            const resultMissing =
              result.state === 'completed' &&
              (!!unfulfilled ||
                (await checkDelivery()).length > 0 ||
                Object.keys(this.store.plan(id).pendingWordParts ?? {}).length > 0 ||
                ((request.requiredResult === 'saved_artifact' || claimsSave) && !saved) ||
                (request.requiredResult === 'editor_change' && !edited))
            if (review) {
              if (resultMissing && files.pendingFiles.length) {
                const pending = files.pendingFiles
                  .slice(0, 12)
                  .map(
                    (file) =>
                      file +
                      (/[\u3400-\u9fff]/u.test(request.input.text)
                        ? ' · 尚未确认交付'
                        : ' · Delivery unconfirmed'),
                  )
                deliveryIssues = [...new Set([...deliveryIssues, ...pending])]
              }
              review = {
                ...review,
                taskId: id,
                ...(delivery.observations.length || deliveryIssues.length
                  ? {
                      delivery: {
                        checked: delivery.observations.slice(0, 32),
                        outstanding: deliveryIssues,
                      },
                    }
                  : {}),
                ...(resultMissing || result.state === 'failed'
                  ? { outcome: edited ? ('partial' as const) : ('failed' as const) }
                  : {}),
              }
            }
            const committed = this.store.finish(
              lease,
              {
                state: resultMissing ? 'failed' : result.state,
                question: result.question,
                reason: resultMissing
                  ? (unfulfilled ?? 'result_not_verified')
                  : result.state === 'failed'
                    ? this.reason(new Error(result.error ?? ''))
                    : undefined,
              },
              snapshot,
              files,
            )
            const resolution = committed.resolution
            if (!resolution) throw new Error('task_invalid_resolution')
            if (review) {
              if (resolution.state === 'cancelled') review.outcome = 'cancelled'
              else if (resolution.state !== 'completed')
                review.outcome = edited || files.savedFiles.length ? 'partial' : 'failed'
              await this.options.saveReview(request.sessionId, review)
            }
            return resolution
          } catch (error) {
            try {
              this.store.finish(lease, { state: 'failed', reason: this.reason(error) })
            } catch {
              /* boot recovery preserves uncertain effects */
            }
            throw error
          } finally {
            this.active.delete(id)
            void this.pump().catch(() => {})
          }
        })()),
    }
    this.active.set(id, {
      lease,
      request,
      binding,
      startedAt,
      execution,
      lastHeartbeat: Date.now(),
    })
    return execution
  }
}

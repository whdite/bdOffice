import { randomUUID } from 'node:crypto'
import {
  addPart,
  ask,
  finishDelivery,
  prepareWork,
  questions,
  verifiedOutputs,
  wakeChild,
} from './dispatch'
import { type Child, type Command, CoordinatorLedger, type Job, type Kind } from './ledger'
import {
  digest,
  messageKey,
  planSchema,
  receiptSchema,
  deliveryReceiptSchema,
  type OfficePlan,
  type OfficeSubmit,
  type OfficeQuery,
  type OfficeControl,
  type OfficeReceipt,
  type Artifact,
  type Binding,
  type SendCommand,
  type DeliveryReceipt,
  type Origin,
} from './protocol'

export interface OfficePort {
  submit(request: OfficeSubmit, signal: AbortSignal): Promise<OfficeReceipt>
  get(query: OfficeQuery, signal: AbortSignal): Promise<OfficeReceipt | null>
  control(command: OfficeControl, signal: AbortSignal): Promise<OfficeReceipt>
  /** Atomically refuse a late admission under this key, or stop the child that already owns it. */
  retire(
    bindingId: string,
    submitRequestId: string,
    signal: AbortSignal,
  ): Promise<OfficeReceipt | null>
}
export interface GatewayPort {
  draft?(
    input: { bindingId: string; parentTaskId: string; origin: Origin; brief: string },
    signal: AbortSignal,
  ): Promise<string>
  get(bindingId: string, deliveryId: string, signal: AbortSignal): Promise<DeliveryReceipt | null>
  send(command: SendCommand, signal: AbortSignal): Promise<DeliveryReceipt>
}
export type PlanResult =
  | { kind: 'office'; plan: OfficePlan }
  | { kind: 'question'; text: string }
  | { kind: 'reply'; text: string }
  | { kind: 'communicate'; text: string }
export interface Planner {
  plan(
    input: { job: Job; binding: Binding; memory: string[] },
    signal: AbortSignal,
  ): Promise<PlanResult>
}
export interface EngineOptions {
  office: OfficePort
  gateway: GatewayPort
  planner: Planner
  verifyArtifact(scope: string, file: Artifact): Promise<unknown>
  storeBrief?(scope: string, text: string): Promise<Artifact>
  pollMs?: number
  leaseMs?: number
  onError?: (error: unknown) => void
}
export class ServiceProblem extends Error {
  constructor(
    message: string,
    readonly permanent = false,
  ) {
    super(message)
  }
}
const terminalOffice = (s: OfficeReceipt['state']) =>
  ['cancelled', 'failed', 'completed'].includes(s)
const terminalJob = (j: Job) => ['completed', 'cancelled', 'failed'].includes(j.stage)
const current = (j: Job, c: Command) =>
  (c.kind === 'office' ? (j.officeRevision ?? j.revision) : j.revision) === c.rev && !terminalJob(j)
const sleepBackoff = (attempt: number) =>
  Math.min(30_000, 500 * 2 ** Math.min(6, Math.max(0, attempt - 1)))

function outputPlan(plan: OfficePlan, outputs: string[]): OfficePlan {
  const templates = Object.fromEntries(
    Object.entries(plan.templates ?? {}).filter(([name]) => outputs.includes(name)),
  )
  return { ...plan, outputs, templates }
}

export class CoordinatorEngine {
  private readonly owner = randomUUID()
  private readonly active = new Map<Promise<void>, Kind>()
  private readonly abort = new AbortController()
  private timer?: ReturnType<typeof setInterval>
  constructor(
    readonly ledger: CoordinatorLedger,
    private readonly options: EngineOptions,
  ) {}
  start() {
    if (this.timer) return
    this.timer = setInterval(() => this.pump(), 150)
    this.timer.unref()
    this.pump()
  }
  pump() {
    if (this.abort.signal.aborted) return
    try {
      while (this.active.size < 12) {
        const limits: Record<Kind, number> = {
          plan: 2,
          communicate: 1,
          office: 4,
          control: 2,
          send: 3,
        }
        for (const kind of this.active.values()) limits[kind]--
        const cmd = this.ledger.claim(
          this.owner,
          this.options.leaseMs ?? 30_000,
          (Object.keys(limits) as Kind[]).filter((k) => limits[k] > 0),
        )
        if (!cmd) return
        const work = this.run(cmd).finally(() => {
          this.active.delete(work)
          this.pump()
        })
        this.active.set(work, cmd.kind)
      }
    } catch (error) {
      this.options.onError?.(error)
    }
  }
  async stop() {
    clearInterval(this.timer)
    this.timer = undefined
    this.abort.abort()
    await Promise.allSettled([...this.active.keys()])
  }
  /** Same entry point used by the host tick, also useful to drain a controlled fixture. */
  async step(): Promise<boolean> {
    const cmd = this.ledger.claim(this.owner, this.options.leaseMs ?? 30_000)
    if (!cmd) return false
    await this.run(cmd)
    return true
  }
  private async run(c: Command) {
    const cancel = new AbortController(),
      lease = this.options.leaseMs ?? 30_000
    const signal = AbortSignal.any([this.abort.signal, cancel.signal])
    const heartbeat = setInterval(
      () => {
        try {
          if (!this.ledger.renew(c, lease)) cancel.abort()
        } catch {
          cancel.abort()
        }
      },
      Math.max(20, Math.floor(lease / 3)),
    )
    heartbeat.unref()
    try {
      const job = this.ledger.get(c.jobId)
      switch (c.kind) {
        case 'plan':
          await this.plan(c, job, signal)
          break
        case 'communicate':
          await this.communicate(c, job, signal)
          break
        case 'office':
          await this.office(c, job, signal)
          break
        case 'send':
          await this.send(c, job, signal)
          break
        case 'control':
          await this.control(c, job, signal)
          break
      }
    } catch (err) {
      this.ledger.settle(c, (j) => {
        const detail = err instanceof Error ? err.message : ''
        const unavailable: Record<Kind, string> = {
          plan: '正在等待本机调度模型，任务已保留。',
          office: '正在等待办公端提供任务或保存回执。',
          control: '正在等待办公端处理这条决定。',
          send: '正在等待渠道返回投递记录。',
          communicate: '正在等待通信服务整理回复。',
        }
        let message = unavailable[c.kind]
        if (err instanceof ServiceProblem && err.permanent) {
          const missing = j.plan?.projectFiles?.find((name) => detail.includes(name))
          message = /input_missing|input_template_missing/.test(detail)
            ? '指定的输入文件' + (missing ? '「' + missing + '」' : '') + '未找到，可在原会话补发。'
            : /ambiguous_input_template/.test(detail)
              ? '输入中有重名的模板，请在原会话指定要使用的版本。'
              : /scope_mismatch/.test(detail)
                ? '此操作超出本次授权的项目或会话。'
                : c.kind === 'control'
                  ? '这项决定已发生变化，请查看最新状态。'
                  : '办公端未能验证此次委托。已确认的成果已保留。'
          if (c.kind === 'control') {
            delete j.controlPending
          } else if (current(j, c)) {
            j.stage = 'failed'
          }
          j.reason = message
          if (j.stage === 'failed')
            addPart(
              this.ledger,
              j,
              { kind: 'text', text: '这项办公任务尚未完成。' + message, notice: true },
              'command-refused:' + c.id,
            )
          this.ledger.save(j, 'command.refused', message)
          return
        }
        if (j.reason !== message && !terminalJob(j)) {
          j.reason = message
          this.ledger.save(j, 'command.waiting', message)
        }
        return sleepBackoff(c.tries)
      })
      this.options.onError?.(err)
    } finally {
      clearInterval(heartbeat)
    }
  }
  private async plan(c: Command, job: Job, signal: AbortSignal) {
    if (!current(job, c) || job.question || job.plan) {
      this.ledger.settle(c, () => {})
      return
    }
    const binding = this.ledger.binding(job.bindingId)!
    const started = Date.now()
    this.ledger.measure(binding.id, job.id, 'core_turns', 1)
    const result = await this.options.planner
      .plan(
        {
          job,
          binding,
          memory: this.ledger.recall(
            binding.id,
            job.origin.sender,
            job.messages.map((m) => m.text).join('\n'),
          ),
        },
        signal,
      )
      .finally(() => this.ledger.measure(binding.id, job.id, 'model_ms', Date.now() - started))
    this.ledger.settle(c, (j) => {
      if (!current(j, c)) return
      delete j.reason
      if (result.kind === 'question') {
        ask(this.ledger, j, {
          id: digest([j.id, c.rev, 'question', result.text]),
          kind: 'clarification',
          text: result.text,
        })
      } else if (result.kind === 'communicate') {
        j.communicationBrief = result.text
        this.ledger.enqueue(j, 'communicate', 'draft')
      } else if (result.kind === 'reply' && !j.materials.length) {
        j.stage = 'returning'
        addPart(this.ledger, j, { kind: 'text', text: result.text, notice: false }, 'answer')
      } else if (result.kind === 'office') {
        const plan = planSchema.parse(result.plan)
        j.plan = plan
        j.stage = 'office'
        if (plan.delivery !== 'none' && plan.recipient) {
          const source = this.ledger.binding(j.bindingId)!
          const prior = j.destination?.approvedByOwner ? j.destination.bindingId : undefined
          const candidates = this.ledger
            .bindings()
            .filter(
              (b) =>
                b.enabled &&
                b.projectId === source.projectId &&
                (b.id === source.id || b.id === prior || source.destinations?.includes(b.id)) &&
                (b.label === plan.recipient || b.id === plan.recipient),
            )
          const namedByUser = j.messages.some((m) => m.text.includes(plan.recipient!))
          const original =
            namedByUser && /^(?:本群|原群|原会话|this (?:chat|group))$/iu.test(plan.recipient)
          delete j.destination
          if (!original && candidates.length === 1 && namedByUser) {
            const target = candidates[0]
            if (target.id !== source.id)
              j.destination = {
                ...target.address,
                bindingId: target.id,
                ...(target.id === prior ? { approvedByOwner: true } : {}),
              }
          } else if (!original)
            ask(this.ledger, j, {
              id: digest([j.id, c.rev, 'recipient', plan.recipient]),
              kind: 'recipient',
              text:
                '办公处理可继续。投递到「' +
                plan.recipient +
                '」需要项目所有者在面板确认收件会话。',
            })
        }
        const child: Child = {
          revision: j.revision,
          plan,
          requestId: digest([j.bindingId, j.id, j.revision, 'office']),
        }
        j.children.push(child)
        this.ledger.enqueue(j, 'office', child.requestId)
      } else throw new ServiceProblem('A file task requires office verification.', true)
      this.ledger.save(j, 'plan.' + result.kind)
    })
  }
  private async communicate(c: Command, job: Job, signal: AbortSignal) {
    if (!current(job, c) || !job.communicationBrief) {
      this.ledger.settle(c, () => {})
      return
    }
    if (!this.options.gateway.draft) throw Error('communication_agent_unavailable')
    const start = performance.now()
    this.ledger.measure(job.bindingId, job.id, 'communication_turns', 1)
    const text = await this.options.gateway
      .draft(
        {
          bindingId: job.bindingId,
          parentTaskId: job.id,
          origin: job.origin,
          brief: job.communicationBrief,
        },
        signal,
      )
      .finally(() =>
        this.ledger.measure(
          job.bindingId,
          job.id,
          'communication_model_ms',
          performance.now() - start,
        ),
      )
    this.ledger.settle(c, (j) => {
      if (!current(j, c)) return
      j.stage = 'returning'
      addPart(this.ledger, j, { kind: 'text', text, notice: false }, 'answer')
      this.ledger.save(j, 'communication.drafted')
    })
  }
  private async office(c: Command, job: Job, signal: AbortSignal) {
    const port = this.options.office,
      child = job.children.find((v) => v.requestId === c.target)
    if (!child || child.stopped) {
      this.ledger.settle(c, () => {})
      return
    }
    const poll = this.options.pollMs ?? 1200
    let receipt: OfficeReceipt | null
    let recoveredAdmission = false
    if (!current(job, c)) {
      receipt = await port.retire(job.bindingId, child.requestId, signal)
    } else {
      if (job.children.some((v) => v.revision < c.rev && !v.stopped)) {
        this.ledger.settle(c, () => poll)
        return
      }
      receipt = await port.get(
        {
          bindingId: job.bindingId,
          requestId: child.requestId,
          afterCursor: child.receipt?.cursor ?? 0,
        },
        signal,
      )
      recoveredAdmission = !!receipt && !child.receipt
      if (!receipt) {
        if (!this.ledger.held(c) || !current(this.ledger.get(job.id), c)) {
          this.ledger.settle(c, () => 0)
          return
        }
        const inputs = job.materials.map((m) => {
          if (!m.artifact) throw Error('attachments_not_ready')
          return m.artifact
        })
        // Retain the last verified version for a differential successor, including work done before a pause.
        const last = job.children
          .filter((ch) => ch.revision < c.rev && ch.receipt?.artifacts.length)
          .at(-1)
        for (const a of last?.receipt?.artifacts ?? [])
          inputs.push({ name: a.name, bytes: a.bytes, sha256: a.sha256 })
        if (child.latestInput) inputs.push(child.latestInput)
        const original =
          job.messages
            .map((m) => m.text)
            .filter(Boolean)
            .join('\n') || child.plan.goal
        const long = original.length > 100000
        if (long && !this.options.storeBrief) throw new ServiceProblem('暂时无法保存完整委托说明。')
        const briefArtifact = long
          ? await this.options.storeBrief!(job.bindingId, original)
          : undefined
        const brief = briefArtifact
          ? original.slice(0, 30000) +
            '\n完整逐条要求见只读的「' +
            briefArtifact.name +
            '」。以下为最近的补充。\n' +
            original.slice(-60000)
          : original
        receipt = await port.submit(
          {
            bindingId: job.bindingId,
            parentTaskId: job.id,
            briefRevision: c.rev,
            requestId: child.requestId,
            brief,
            ...(briefArtifact ? { briefArtifact } : {}),
            plan: child.plan,
            inputs,
          },
          signal,
        )
      }
    }
    if (receipt) {
      receipt = receiptSchema.parse(receipt)
      if (receipt.briefRevision !== undefined && receipt.briefRevision !== child.revision)
        throw new ServiceProblem('office_revision_mismatch', true)
      if (child.receipt && receipt.taskId !== child.receipt.taskId)
        throw Error('office_identity_changed')
      for (const ref of receipt.artifacts)
        await this.options.verifyArtifact(job.bindingId, {
          name: ref.name,
          bytes: ref.bytes,
          sha256: ref.sha256,
        })
    }
    const applied = this.ledger.settle(c, (j) => {
      const ch = j.children.find((v) => v.requestId === c.target)!
      if (
        receipt &&
        (recoveredAdmission || receipt.duplicate) &&
        !ch.receipt &&
        !ch.recoveredAdmission
      ) {
        ch.recoveredAdmission = true
        this.ledger.measure(j.bindingId, j.id, 'admission_recovered', 1)
      }
      if (receipt?.modelTurns && receipt.modelTurns > (ch.receipt?.modelTurns ?? 0))
        this.ledger.measure(
          j.bindingId,
          j.id,
          'office_model_turns',
          receipt.modelTurns - (ch.receipt?.modelTurns ?? 0),
        )
      if (receipt?.activeMs && receipt.activeMs > (ch.receipt?.activeMs ?? 0))
        this.ledger.measure(
          j.bindingId,
          j.id,
          'office_active_ms',
          receipt.activeMs - (ch.receipt?.activeMs ?? 0),
        )
      if (receipt && (!ch.receipt || receipt.revision >= ch.receipt.revision)) ch.receipt = receipt
      if (!current(j, c)) {
        if (!receipt || terminalOffice(receipt.state)) ch.stopped = true
        if (receipt?.state === 'interrupted' && receipt.decision?.kind === 'conflict') {
          j.reason = receipt.decision.text
          if (
            !j.question ||
            (j.question.child === ch.requestId && j.question.id !== receipt.decision.id)
          )
            ask(this.ledger, j, {
              id: receipt.decision.id,
              child: ch.requestId,
              kind: 'conflict',
              text: j.reason,
            })
        }
        if (ch.stopped && j.question?.child === ch.requestId) {
          delete j.question
          if (!j.plan) prepareWork(this.ledger, j)
        }
        this.persistReceipt(
          j,
          c,
          receipt ?? { taskId: ch.requestId, state: 'cancelled', revision: 0, artifacts: [] },
        )
        return ch.stopped ? undefined : poll
      }
      if (!receipt) return poll
      if (ch.receipt !== receipt) return poll
      if (receipt.decision) {
        if (receipt.decision.id !== j.question?.id) {
          ask(this.ledger, j, {
            ...receipt.decision,
            child: ch.requestId,
            officeRevision: receipt.revision,
          })
          this.ledger.save(j, 'office.attention')
        } else this.persistReceipt(j, c, receipt)
        return poll
      }
      if (j.question?.child === ch.requestId) delete j.question
      if (receipt.state === 'completed') {
        ch.stopped = true
        delete j.reason
        for (const a of receipt.artifacts) {
          for (const previous of j.children) {
            if (previous.requestId === ch.requestId) continue
            for (const old of previous.receipt?.artifacts ?? [])
              if (old.name === a.name && old.sha256 !== a.sha256)
                this.ledger.forget(j.bindingId, 'evidence', old.evidence)
          }
          this.ledger.remember(
            j.bindingId,
            'evidence',
            a.evidence,
            j.id,
            '已验收的历史文件 ' + a.name + '，版本 ' + a.sha256 + '，证据 ' + a.evidence,
          )
        }
        const plan = j.plan ?? ch.plan,
          files = verifiedOutputs(j)
        const missing =
          ch.plan.result === 'saved_artifact'
            ? ch.plan.outputs.filter((name) => !receipt!.artifacts.some((a) => a.name === name))
            : []
        if (missing.length) {
          if (ch.repairOf) {
            j.stage = 'failed'
            j.reason =
              '办公端修正后仍缺少保存证据：' + missing.join('、') + '。已验收的版本已保留。'
            addPart(
              this.ledger,
              j,
              { kind: 'text', text: j.reason, notice: true },
              'missing-output:' + ch.requestId,
            )
          } else {
            const repair: Child = {
              revision: ch.revision,
              repairOf: ch.requestId,
              plan: outputPlan(ch.plan, missing),
              requestId: digest([ch.requestId, 'missing', missing]),
              ...(ch.latestInput ? { latestInput: ch.latestInput } : {}),
            }
            j.children.push(repair)
            wakeChild(this.ledger, j, repair)
            j.stage = 'office'
            j.reason = '正在补齐 ' + missing.join('、') + ' 的保存证据。'
          }
          this.ledger.save(j, 'office.missing_outputs')
          return
        }
        if (j.children.some((v) => v.revision === ch.revision && !v.stopped)) {
          this.ledger.save(j, 'office.part_verified')
          return
        }
        this.ledger.measure(
          j.bindingId,
          j.id,
          'accepted_to_verified_ms',
          this.ledger.now() - j.createdAt,
        )
        if (plan.delivery === 'none') {
          j.stage = 'completed'
        } else {
          j.stage = 'returning'
          if (plan.delivery === 'answer' && receipt.answer?.trim())
            addPart(this.ledger, j, { kind: 'text', text: receipt.answer, notice: false }, 'answer')
          if (plan.delivery === 'files') {
            if (receipt.answer?.trim())
              addPart(
                this.ledger,
                j,
                {
                  kind: 'text',
                  text: '已保存并核验：' + plan.outputs.join('、') + '。',
                  notice: false,
                },
                'answer',
              )
            for (const name of plan.outputs) {
              const a = files.get(name)
              if (!a) throw new ServiceProblem('办公端缺少「' + name + '」的保存证据。', true)
              const exists = j.parts.some(
                (p) =>
                  !p.supersededBy &&
                  p.command.briefRevision === j.revision &&
                  p.command.part.kind === 'file' &&
                  p.command.part.artifact.name === a.name &&
                  p.command.part.artifact.sha256 === a.sha256,
              )
              if (!exists)
                addPart(
                  this.ledger,
                  j,
                  { kind: 'file', artifact: { name: a.name, bytes: a.bytes, sha256: a.sha256 } },
                  'file:' + ch.requestId + ':' + a.name + ':' + a.sha256,
                )
            }
          } else if (!receipt.answer?.trim()) {
            addPart(
              this.ledger,
              j,
              { kind: 'text', text: '办公任务已完成。', notice: false },
              'answer',
            )
          }
        }
        this.ledger.save(j, 'office.verified')
        return
      }
      if (terminalOffice(receipt.state)) {
        ch.stopped = true
        j.stage = receipt.state === 'cancelled' ? 'cancelled' : 'failed'
        j.reason =
          receipt.state === 'cancelled'
            ? '办公子任务已取消。'
            : '办公端未完成本次验收，已保留可核对的步骤。'
        if (j.stage === 'failed')
          addPart(
            this.ledger,
            j,
            {
              kind: 'text',
              text: '办公任务尚未通过验收。可引用原消息补充要求，已核实的步骤会保留。',
              notice: true,
            },
            'office-incomplete:' + ch.requestId,
          )
      } else if (receipt.reason)
        j.reason =
          receipt.state === 'interrupted'
            ? '办公端正在核对上一次文件写入。'
            : '办公端已记录当前步骤，正在等待续办。'
      this.persistReceipt(j, c, receipt)
      return ch.stopped ? undefined : poll
    })
    if (!applied && receipt) this.ledger.late(c, receipt)
  }
  private persistReceipt(j: Job, c: Command, receipt: OfficeReceipt) {
    // Do not advance the parent revision every time an unchanged worker is polled.
    const before = this.ledger.get(c.jobId)
    if (digest(before) !== digest(j)) this.ledger.save(j, 'office.' + receipt.state)
  }
  private async send(c: Command, job: Job, signal: AbortSignal) {
    const part = job.parts.find((v) => v.command.deliveryId === c.target)
    if (!part || part.reviewed || part.supersededBy) {
      this.ledger.settle(c, () => {})
      return
    }
    const notice = part.command.part.kind === 'text' && part.command.part.notice
    const permitted = (j: Job) =>
      j.revision === c.rev &&
      !j.parts.some((p) => p.command.deliveryId === c.target && (p.supersededBy || p.reviewed)) &&
      (notice
        ? j.stage !== 'cancelled' || part.terminalNotice
        : j.stage === 'returning' && !j.recipientRequest) &&
      (!part.decision || questions(j).some((q) => q.id === part.decision))
    let receipt =
      this.ledger.lateConfirmation(c) ??
      (await this.options.gateway.get(job.bindingId, c.target, signal))
    const foundConfirmation = receipt?.state === 'confirmed'
    const retryingKnownFailure = receipt?.state === 'not_applied' && receipt.retryable
    if (
      (!receipt || (receipt.state === 'not_applied' && receipt.retryable)) &&
      this.ledger.held(c) &&
      permitted(this.ledger.get(job.id))
    ) {
      const payload = part.command.part
      if (payload.kind === 'file') {
        await this.options.verifyArtifact(job.bindingId, payload.artifact)
        if (job.plan?.versionPolicy === 'latest') {
          const child = [...job.children]
            .reverse()
            .find((ch) =>
              ch.receipt?.artifacts.some(
                (a) => a.sha256 === payload.artifact.sha256 && a.name === payload.artifact.name,
              ),
            )
          if (!child?.receipt) throw Error('missing_office_receipt')
          const snapshot = await this.options.office.get(
            { bindingId: job.bindingId, taskId: child.receipt.taskId, checkCurrent: true },
            signal,
          )
          const latest = snapshot?.observed?.find((v) => v.name === payload.artifact.name)
          if (latest?.state !== 'same') {
            this.ledger.settle(c, (j) => {
              if (!permitted(j)) return
              if (latest?.state === 'changed' && latest.artifact) {
                const key = digest([
                  j.id,
                  j.revision,
                  'recheck',
                  latest.artifact.name,
                  latest.artifact.sha256,
                ])
                const pending = j.parts.find((p) => p.command.deliveryId === c.target)!
                pending.supersededBy = key
                if (!j.children.some((ch) => ch.requestId === key)) {
                  const revised: Child = {
                    requestId: key,
                    revision: j.officeRevision ?? j.revision,
                    plan: outputPlan(child.plan, [latest.name]),
                    latestInput: latest.artifact,
                  }
                  j.children.push(revised)
                  wakeChild(this.ledger, j, revised)
                }
                j.stage = 'office'
                j.reason = '终稿已修改，正在重新验收最新版。'
                this.ledger.save(j, 'output.revised')
                return
              }
              const reason = '正在等待最新版文件保存并可供核对。'
              if (j.reason !== reason) {
                j.reason = reason
                this.ledger.save(j, 'output.waiting')
              }
              return this.options.pollMs ?? 1200
            })
            return
          }
        }
      }
      if (permitted(this.ledger.get(job.id)))
        receipt = await this.options.gateway.send(part.command, signal)
    }
    if (!receipt) {
      this.ledger.settle(c, (j) =>
        j.revision === c.rev &&
        !terminalJob(j) &&
        !notice &&
        !j.parts.find((p) => p.command.deliveryId === c.target)?.supersededBy
          ? (this.options.pollMs ?? 1200)
          : undefined,
      )
      return
    }
    const outcome = deliveryReceiptSchema.parse(receipt)
    if (outcome.deliveryId !== c.target) throw Error('delivery_identity_changed')
    const applied = this.ledger.settle(c, (j) => {
      const p = j.parts.find((v) => v.command.deliveryId === c.target)!
      if (p.reviewed || p.supersededBy) {
        this.ledger.late(c, outcome)
        return
      }
      const changed = digest(p.receipt ?? null) !== digest(outcome)
      if (
        outcome.state === 'confirmed' &&
        p.receipt?.state !== 'confirmed' &&
        (foundConfirmation ||
          retryingKnownFailure ||
          p.receipt?.state === 'unknown' ||
          p.receipt?.state === 'not_applied')
      )
        p.recovered = true
      if (outcome.transportMs !== undefined && p.receipt?.transportMs !== outcome.transportMs)
        this.ledger.measure(
          j.bindingId,
          j.id,
          'channel_ms',
          Math.max(0, outcome.transportMs - (p.receipt?.transportMs ?? 0)),
        )
      p.receipt = outcome
      if (outcome.platformId)
        this.ledger.alias(
          j.bindingId,
          messageKey(part.command.address, outcome.platformId),
          j.id,
          part.decision,
        )
      if (outcome.state === 'confirmed') delete p.question
      if (
        !notice &&
        outcome.state === 'unknown' &&
        (j.revision !== c.rev || j.stage === 'cancelled') &&
        !p.question
      ) {
        ask(this.ledger, j, {
          id: digest([j.id, c.target, 'delivery']),
          kind: 'delivery',
          deliveryId: c.target,
          text:
            '第 ' +
            c.rev +
            ' 版的' +
            (p.command.part.kind === 'file' ? p.command.part.artifact.name : '回复正文') +
            '在发送中断开。请在收件会话核实并登记结果。',
        })
      }
      if (permitted(j) && !notice) {
        if (outcome.state === 'not_applied' && outcome.reason === 'recipient_changed') {
          ask(this.ledger, j, {
            kind: 'recipient',
            id: digest([j.id, j.revision, 'target_changed']),
            text: '收件会话的授权已变更。已验收终稿保留，请在面板选择当前获准的收件会话。',
          })
          this.ledger.save(j, 'destination.recheck')
          return
        }
        if (outcome.state === 'not_applied' && outcome.reason === 'sender_removed') {
          j.stage = 'failed'
          j.reason = '派工成员的项目授权已变更，已终止待发交付。'
          this.ledger.save(j, 'delivery.revoked')
          return
        }
        if (outcome.state === 'unknown') j.reason = '文件或消息已提交渠道，投递结果待核对。'
        if (outcome.state === 'not_applied') j.reason = outcome.reason ?? '该分件尚未送出。'
        if (
          (outcome.state === 'unknown' ||
            (outcome.state === 'not_applied' && !outcome.retryable)) &&
          !p.question
        )
          ask(this.ledger, j, {
            id: digest([j.id, c.target, 'delivery']),
            kind: 'delivery',
            deliveryId: c.target,
            text:
              (p.command.part.kind === 'file' ? p.command.part.artifact.name : '回复正文') +
              ' · ' +
              j.reason +
              ' 请核对原会话，需要补发时仅发送该项。',
          })
        finishDelivery(j)
      }
      if (changed || digest(j) !== digest(this.ledger.get(j.id)))
        this.ledger.save(j, 'delivery.' + outcome.state)
      if (changed && outcome.state === 'unknown')
        this.ledger.measure(j.bindingId, j.id, 'unknown_deliveries', 1)
      if (outcome.state === 'started') return this.options.pollMs ?? 1200
      if (outcome.state === 'unknown') return Math.max(15_000, this.options.pollMs ?? 0)
      if (permitted(j) && outcome.state === 'not_applied' && outcome.retryable)
        return sleepBackoff(c.tries)
    })
    if (!applied) this.ledger.late(c, outcome)
  }
  private async control(c: Command, job: Job, signal: AbortSignal) {
    const cmd = this.ledger.decision<OfficeControl>(c.target)
    if (job.controlPending !== cmd.requestId || job.revision !== c.rev) {
      this.ledger.settle(c, () => {})
      return
    }
    const r = await this.options.office.control(cmd, signal)
    this.ledger.settle(c, (j) => {
      if (j.controlPending !== cmd.requestId) return
      delete j.controlPending
      const child = j.children.find((v) => v.receipt?.taskId === cmd.taskId)
      if (r.controlStatus === 'superseded') {
        if (child) {
          if (!child.receipt || r.revision >= child.receipt.revision) child.receipt = r
          if (j.question?.id === cmd.decisionId && r.decision?.id !== cmd.decisionId)
            delete j.question
          if (!child.stopped) wakeChild(this.ledger, j, child)
        }
        this.ledger.save(j, 'office.control_superseded', r.state)
        return
      }
      if (j.question?.id === cmd.decisionId) delete j.question
      if (child && ['resume', 'retry', 'reconcile'].includes(cmd.action)) {
        child.stopped = terminalOffice(r.state)
        child.receipt = r
        if (
          j.stage !== 'cancelled' &&
          child.revision === (j.officeRevision ?? j.revision) &&
          !child.stopped
        )
          j.stage = 'office'
        if (!child.stopped) wakeChild(this.ledger, j, child)
      }
      this.ledger.save(j, 'office.controlled', r.state)
    })
  }
}

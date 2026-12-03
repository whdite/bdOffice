import {
  CoordinatorLedger,
  type Child,
  type Job,
  type Part,
  type Question,
  type DecisionAction,
} from './ledger'
import {
  digest,
  gatewayEventSchema,
  messageKey,
  roomKey,
  type Binding,
  type DeliveryPart,
  type GatewayEvent,
  type MessageEvent,
  type Origin,
  type SendCommand,
} from './protocol'

const separate = /^(?:另一件事|另一个任务|新任务|另起|new (?:task|request)\b)/iu
const correction =
  /^(?:补充|更正|纠正|改为|只改|只用|不要覆盖|另附|附件在这|correction\b|amend\b|only change\b)/iu
const status = /^(?:\/status|进度|查进度|查看进度|进展如何|做到哪了)[？?。！! ]*$/iu
const cancel =
  /^(?:\/cancel|\/stop|取消(?:这个|该)?任务|取消|停止(?:这个|该)?任务|停止)[。！! ]*$/iu
const allow = /^(?:\/allow|同意|允许|批准)[。！! ]*$/iu
const allowRound = /^(?:允许本轮|allow-round)[。.!！ ]*$/iu
const deny = /^(?:\/deny|不同意|拒绝)[。！! ]*$/iu
const ambiguous =
  /^(?:这份|那份|刚才那项|上一份|还是用|再调整|接着|that (?:file|one)|the previous)/iu
const decisionCode = (j: Job, q: Question) => digest([j.id, q.id]).slice(0, 8)
const terminal = (j: Job) => ['completed', 'failed', 'cancelled'].includes(j.stage)
export function questions(job: Job): Question[] {
  return [
    job.question,
    job.recipientRequest,
    ...job.parts.filter((p) => !p.supersededBy && !p.reviewed).map((p) => p.question),
  ].filter((q): q is Question => !!q)
}

export function describeJob(job: Job): string {
  const stages: Record<Job['stage'], string> = {
    materials: '正在准备附件',
    planning: '已接单',
    office: '办公处理中',
    returning: '正在回传',
    completed: '已完成',
    cancelled: '已取消',
    failed: '未完成',
  }
  const current = job.parts.filter(
    (p) =>
      !p.supersededBy && p.command.briefRevision === job.revision && p.command.part.kind === 'file',
  )
  const files = current.length
    ? '，附件已确认 ' +
      current.filter((p) => p.receipt?.state === 'confirmed').length +
      '/' +
      current.length
    : ''
  const question = questions(job)[0]
  return (
    stages[job.stage] +
    files +
    (question ? '。' + question.text : job.reason ? '。' + job.reason : '')
  )
}
export function addPart(
  store: CoordinatorLedger,
  job: Job,
  part: DeliveryPart,
  key: string,
  replyTo = job.origin.messageId,
  decision?: string,
): Part {
  const deliveryId = digest([job.bindingId, job.id, job.revision, key])
  const existing = job.parts.find((p) => p.command.deliveryId === deliveryId)
  if (existing) return existing
  const to = part.kind === 'text' && part.notice ? undefined : job.destination
  const { tenant, connection, chat, thread } = to ? { ...to, thread: undefined } : job.origin
  const command: SendCommand = {
    parentTaskId: job.id,
    bindingId: job.bindingId,
    briefRevision: job.revision,
    deliveryId,
    address: { tenant, connection, chat, ...(thread ? { thread } : {}) },
    replyTo,
    part,
    ...(to ? { targetBindingId: to.bindingId } : {}),
  }
  const result = {
    command,
    ...(decision ? { decision } : {}),
    ...(/^status:|^cancel:/u.test(key) ||
    (decision &&
      questions(job).some((q) => q.id === decision && ['delivery', 'conflict'].includes(q.kind)))
      ? { terminalNotice: true }
      : {}),
  }
  job.parts.push(result)
  store.enqueue(job, 'send', deliveryId)
  return result
}
export function ask(store: CoordinatorLedger, job: Job, question: Question) {
  if (question.kind === 'recipient') job.recipientRequest = question
  else if (question.kind === 'delivery') {
    const part = job.parts.find((p) => p.command.deliveryId === question.deliveryId)
    if (!part) throw Error('delivery_not_found')
    part.question = question
  } else job.question = question
  const code = decisionCode(job, question)
  const historical =
    question.kind === 'delivery' &&
    (job.stage === 'cancelled' ||
      job.parts.find((p) => p.command.deliveryId === question.deliveryId)?.command.briefRevision !==
        job.revision)
  const how =
    question.kind === 'approval'
      ? '同意 ' + code + (question.allowRound ? ' / 允许本轮 ' + code : '') + ' / 拒绝 ' + code
      : question.kind === 'delivery'
        ? '答 ' + code + (historical ? ' 已收到 / 未收到' : ' 已收到 / 核实未收到请补发')
        : question.kind === 'conflict'
          ? '答 ' + code + ' 已核对'
          : '答 ' + code + ' 回答内容'
  addPart(
    store,
    job,
    {
      kind: 'text',
      text:
        question.text +
        (question.kind === 'recipient' ? '' : '\n可引用本条回复，或发送「' + how + '」。'),
      notice: true,
    },
    'decision:' + question.id,
    job.origin.messageId,
    question.id,
  )
}
export function prepareWork(store: CoordinatorLedger, job: Job, waitMs = 0) {
  if (terminal(job) || job.question) return
  const missing = job.materials.filter((m) => !m.artifact)
  if (missing.length) {
    job.stage = 'materials'
    const failed = missing.find((m) => m.error)
    if (failed) job.reason = '请在原会话补发「' + failed.name + '」。'
    return
  }
  job.stage = 'planning'
  delete job.reason
  store.db
    .prepare(
      "UPDATE commands SET status='ready',due=? WHERE job=? AND rev=? AND kind='plan' AND status='done'",
    )
    .run(store.now() + waitMs, job.id, job.revision)
  store.enqueue(job, 'plan', 'brief', store.now() + waitMs)
}
export function addMessage(
  store: CoordinatorLedger,
  job: Job,
  event: MessageEvent,
  initial: boolean,
  delay: number,
) {
  if (!initial) {
    job.revision++
    delete job.officeRevision
    delete job.communicationBrief
    delete job.plan
    delete job.question
    delete job.recipientRequest
    delete job.reason
    delete job.controlPending
    job.stage = 'materials'
    // Previously issued Office commands settle their receipts before the successor can edit.
    for (const child of job.children.filter((c) => !c.stopped)) wakeChild(store, job, child)
  }
  const key = messageKey(event.origin, event.origin.messageId)
  if (event.edited) {
    job.messages = job.messages.filter((m) => m.key !== key)
    job.materials = job.materials.filter((m) => m.source !== key)
  }
  job.messages.push({ key, text: event.text })
  for (const a of event.attachments) {
    // A replacement for the missing file, explicitly attached to this task.
    const failed = job.materials.findIndex((m) => m.error && m.name === a.name)
    if (failed >= 0) job.materials.splice(failed, 1)
    job.materials.push({ key: digest([event.key, a.ref]), source: key, name: a.name })
  }
  store.save(job, initial ? 'accepted' : 'brief.revised')
  store.alias(job.bindingId, key, job.id)
  prepareWork(store, job, delay)
  store.save(job, 'work.buffered')
}
export function wakeChild(store: CoordinatorLedger, job: Job, child: Child) {
  const target = child.requestId
  const commandId = digest([job.id, child.revision, 'office', target])
  store.db
    .prepare("UPDATE commands SET status='ready',due=? WHERE id=? AND status IN ('ready','done')")
    .run(store.now(), commandId)
  store.enqueue(job, 'office', target, store.now(), child.revision)
}

/** Verified versions for the latest content requirements, including targeted repairs. */
export function verifiedOutputs(job: Job) {
  const generation = job.officeRevision ?? job.revision
  const files = new Map<string, NonNullable<Child['receipt']>['artifacts'][number]>()
  for (const child of job.children) {
    if (child.revision !== generation || child.receipt?.state !== 'completed') continue
    for (const artifact of child.receipt.artifacts)
      if (child.plan.outputs.includes(artifact.name)) files.set(artifact.name, artifact)
  }
  return files
}

export interface ControlInput {
  jobId: string
  bindingId: string
  requestId: string
  expectedRevision: number
  actor: string
  action: DecisionAction | 'amend' | 'delivered' | 'undelivered' | 'resend' | 'retarget'
  decisionId?: string
  text?: string
  deliveryId?: string
  destinationId?: string
  allowRound?: boolean
}
function changeDestination(store: CoordinatorLedger, job: Job, targetId: string, owner: boolean) {
  const source = store.binding(job.bindingId)!,
    target = store.binding(targetId)
  if (
    !target ||
    !target.enabled ||
    target.projectId !== source.projectId ||
    (!owner && targetId !== source.id && !source.destinations?.includes(targetId))
  )
    throw Error('destination_not_authorized')
  if (job.stage === 'cancelled') throw Error('task_ended')
  if ((job.destination?.bindingId ?? job.bindingId) === targetId && !job.recipientRequest) return
  const generation = job.officeRevision ?? job.revision
  const saved = job.children
    .filter((c) => c.revision === generation && c.receipt?.state === 'completed')
    .at(-1)
  const files = verifiedOutputs(job)
  job.revision++
  job.destination =
    targetId === source.id
      ? undefined
      : { ...target.address, bindingId: targetId, ...(owner ? { approvedByOwner: true } : {}) }
  if (job.recipientRequest) store.measure(job.bindingId, job.id, 'human_decisions', 1)
  delete job.recipientRequest
  delete job.reason
  if (job.plan && job.children.some((c) => c.revision === generation && !c.stopped))
    job.officeRevision = generation
  else if (
    saved &&
    job.plan &&
    (job.plan.delivery !== 'files' || job.plan.outputs.every((name) => files.has(name)))
  ) {
    job.officeRevision = generation
    job.stage = 'returning'
    if (job.plan.delivery === 'files') {
      for (const name of job.plan.outputs) {
        const a = files.get(name)!
        addPart(
          store,
          job,
          { kind: 'file', artifact: { name: a.name, bytes: a.bytes, sha256: a.sha256 } },
          'retarget:' + a.sha256 + ':' + name,
        )
      }
    } else if (job.plan.delivery === 'answer')
      addPart(
        store,
        job,
        { kind: 'text', text: saved.receipt?.answer || '办公任务已完成。', notice: false },
        'retarget-answer',
      )
    else job.stage = 'completed'
  } else {
    delete job.officeRevision
    delete job.plan
    job.stage = 'materials'
    prepareWork(store, job)
  }
}
function resolveRouting(store: CoordinatorLedger, job: Job, answer: string) {
  const choices = job.question?.choices ?? []
  if (/^(?:0|新任务|new)$/iu.test(answer)) {
    delete job.question
    prepareWork(store, job)
    return
  }
  const targetId = choices[Number(answer) - 1] ?? choices.find((v) => v === answer)
  if (!targetId) throw Error('invalid_task_choice')
  const dest = store.get(targetId)
  if (
    dest.bindingId !== job.bindingId ||
    !sameOwner(dest, job.origin) ||
    dest.stage === 'cancelled'
  )
    throw Error('task_choice_changed')
  dest.revision++
  dest.messages.push(...job.messages)
  dest.materials.push(...job.materials)
  dest.stage = 'materials'
  delete dest.plan
  delete dest.officeRevision
  delete dest.question
  delete dest.recipientRequest
  delete dest.reason
  delete dest.controlPending
  for (const child of dest.children.filter((c) => !c.stopped)) wakeChild(store, dest, child)
  store.db.prepare('UPDATE inbox SET job=? WHERE job=?').run(dest.id, job.id)
  store.db.prepare('UPDATE aliases SET job=?,decision=NULL WHERE job=?').run(dest.id, job.id)
  delete job.question
  job.stage = 'completed'
  job.reason = '补充已归入 ' + dest.id
  prepareWork(store, dest)
  store.save(dest, 'brief.routed')
}
export function applyControl(
  store: CoordinatorLedger,
  input: ControlInput,
  localOwner = false,
): Job {
  return store.tx(() => {
    const job = store.get(input.jobId)
    if (job.bindingId !== input.bindingId || (!localOwner && job.origin.sender !== input.actor))
      throw Error('control_scope_mismatch')
    if (!store.recordDecision(input.requestId, input, job)) return job
    if (job.version !== input.expectedRevision) throw Error('stale_parent_revision')
    if (
      ['answer', 'allow', 'deny', 'reconcile', 'resend', 'delivered', 'undelivered'].includes(
        input.action,
      )
    )
      store.measure(job.bindingId, job.id, 'human_decisions', 1)
    if (input.action === 'cancel') {
      if (job.stage === 'completed') throw Error('task_ended')
      job.stage = 'cancelled'
      delete job.question
      delete job.recipientRequest
      delete job.controlPending
      for (const child of job.children.filter((c) => !c.stopped)) wakeChild(store, job, child)
    } else if (input.action === 'retarget') {
      if (!input.destinationId) throw Error('destination_missing')
      if (input.decisionId && input.decisionId !== job.recipientRequest?.id)
        throw Error('stale_decision')
      changeDestination(store, job, input.destinationId, localOwner)
    } else if (input.action === 'amend') {
      if (!input.text?.trim() || job.stage === 'cancelled') throw Error('invalid_amendment')
      addMessage(
        store,
        job,
        {
          kind: 'message',
          bindingId: job.bindingId,
          key: input.requestId,
          origin: { ...job.origin, messageId: input.requestId },
          text: input.text,
          attachments: [],
        },
        false,
        0,
      )
    } else if (
      input.action === 'delivered' ||
      input.action === 'undelivered' ||
      input.action === 'resend'
    ) {
      const part = job.parts.find((p) => p.command.deliveryId === input.deliveryId)
      if (
        !part ||
        part.reviewed ||
        part.supersededBy ||
        !input.text?.trim() ||
        (input.decisionId && input.decisionId !== part.question?.id) ||
        !['unknown', 'not_applied'].includes(part.receipt?.state ?? '')
      )
        throw Error('no_unresolved_delivery')
      const canResend = job.stage === 'returning' && part.command.briefRevision === job.revision
      if (
        (input.action === 'resend' && !canResend) ||
        (input.action === 'undelivered' && canResend)
      )
        throw Error('delivery_revision_changed')
      if (input.action === 'delivered') {
        part.receipt = {
          ...(part.receipt?.effects ? { effects: part.receipt.effects } : {}),
          ...(part.receipt?.transportMs !== undefined
            ? { transportMs: part.receipt.transportMs }
            : {}),
          deliveryId: part.command.deliveryId,
          state: 'confirmed',
          reason: input.text,
        }
        part.reviewed = true
      } else if (input.action === 'undelivered') {
        part.receipt = {
          ...(part.receipt?.effects ? { effects: part.receipt.effects } : {}),
          ...(part.receipt?.transportMs !== undefined
            ? { transportMs: part.receipt.transportMs }
            : {}),
          deliveryId: part.command.deliveryId,
          state: 'not_applied',
          retryable: false,
          reason: input.text,
        }
        part.reviewed = true
      } else {
        const replacement = addPart(
          store,
          job,
          part.command.part,
          'explicit-resend:' + input.requestId,
          part.command.replyTo,
        )
        part.supersededBy = replacement.command.deliveryId
        delete job.reason
      }
      delete part.question
      finishDelivery(job)
    } else {
      const question = input.decisionId
        ? questions(job).find((q) => q.id === input.decisionId)
        : job.question
      if (input.action === 'answer' || input.action === 'allow' || input.action === 'deny') {
        if (!question || input.decisionId !== question.id) throw Error('stale_decision')
        if (input.allowRound && (input.action !== 'allow' || !question.allowRound))
          throw Error('invalid_decision')
        if (
          input.action === 'answer'
            ? !['clarification', 'routing'].includes(question.kind) || !input.text?.trim()
            : question.kind !== 'approval'
        )
          throw Error('invalid_decision')
      }
      if (job.controlPending) throw Error('decision_in_progress')
      if (input.action === 'answer' && question?.kind === 'routing') {
        resolveRouting(store, job, input.text!.trim())
        store.save(job, 'routing.resolved')
        return job
      }
      if (
        input.action === 'reconcile' &&
        (!question || question.kind !== 'conflict' || question.id !== input.decisionId)
      )
        throw Error('stale_decision')
      if (
        terminal(job) &&
        input.action !== 'retry' &&
        !(input.action === 'reconcile' && job.stage === 'cancelled')
      )
        throw Error('task_ended')
      const child = question?.child
        ? job.children.find((c) => c.requestId === question.child)
        : [...job.children]
            .reverse()
            .find((c) => c.revision === (job.officeRevision ?? job.revision) && c.receipt)
      if (!child?.receipt) {
        if (input.action !== 'answer' || !input.text) throw Error('office_task_unavailable')
        addMessage(
          store,
          job,
          {
            kind: 'message',
            bindingId: job.bindingId,
            key: input.requestId,
            origin: { ...job.origin, messageId: input.requestId },
            text: input.text,
            attachments: [],
          },
          false,
          0,
        )
      } else {
        const payload = {
          taskId: child.receipt.taskId,
          requestId: input.requestId,
          expectedRevision: child.receipt.revision,
          bindingId: job.bindingId,
          action: input.action,
          ...(input.allowRound ? { allowRound: true } : {}),
          ...(input.action === 'reconcile'
            ? {
                continueAfterReview:
                  job.stage !== 'cancelled' &&
                  child.revision === (job.officeRevision ?? job.revision),
              }
            : {}),
          ...(question && input.decisionId ? { decisionId: question.id } : {}),
          ...(input.text ? { answer: input.text } : {}),
        }
        store.db
          .prepare('UPDATE decisions SET payload=? WHERE id=?')
          .run(JSON.stringify(payload), input.requestId)
        job.controlPending = input.requestId
        store.enqueue(job, 'control', input.requestId)
      }
    }
    store.save(job, 'control.' + input.action)
    return job
  })
}
export function finishDelivery(job: Job) {
  if (job.stage !== 'returning' || job.recipientRequest) return
  const parts = job.parts.filter(
    (p) =>
      !p.supersededBy &&
      p.command.briefRevision === job.revision &&
      !(p.command.part.kind === 'text' && p.command.part.notice),
  )
  if (
    job.plan?.delivery === 'files' &&
    !job.plan.outputs.every((name) =>
      parts.some(
        (p) =>
          p.command.part.kind === 'file' &&
          p.command.part.artifact.name === name &&
          p.receipt?.state === 'confirmed',
      ),
    )
  )
    return
  if (parts.length && parts.every((p) => p.receipt?.state === 'confirmed')) {
    job.stage = 'completed'
    delete job.reason
  }
}
function sameOwner(job: Job, origin: Origin) {
  return job.origin.sender === origin.sender && roomKey(job.origin) === roomKey(origin)
}

// An obsolete or mistyped chat decision is one processed message. Roll back its
// attempted control without holding the durable intake cursor or other conversations.
function chatControl(
  store: CoordinatorLedger,
  job: Job,
  input: ControlInput,
  replyTo: string,
): Job {
  store.db.exec('SAVEPOINT chat_control')
  try {
    const next = applyControl(store, input)
    store.db.exec('RELEASE chat_control')
    return next
  } catch (error) {
    store.db.exec('ROLLBACK TO chat_control; RELEASE chat_control')
    const known: Record<string, string> = {
      task_ended: '这项任务已经结束。',
      stale_decision: '这条决定已更新。',
      invalid_task_choice: '请回复问题中列出的任务编号。',
      task_choice_changed: '对应的任务已变更。',
      invalid_decision: '请按原问题给出的选项回复。',
      invalid_amendment: '请补充新的要求。',
      decision_in_progress: '该决定正在处理。',
      office_task_unavailable: '办公任务仍在受理。',
      delivery_revision_changed: '这一版的交付目标已更新。',
      no_unresolved_delivery: '这一项投递已有核对结果。',
      stale_parent_revision: '任务状态已更新。',
    }
    const reason = error instanceof Error ? known[error.message] : undefined
    if (!reason) throw error
    const current = store.get(job.id)
    addPart(
      store,
      current,
      { kind: 'text', text: reason + ' ' + describeJob(current), notice: true },
      'status:decision:' + input.requestId,
      replyTo,
    )
    store.save(current, 'control.inapplicable')
    return current
  }
}

function receive(
  store: CoordinatorLedger,
  binding: Binding,
  event: GatewayEvent,
  delay: number,
): string | undefined {
  if (roomKey(binding.address) !== roomKey(event.origin)) throw Error('source_scope_mismatch')
  if (binding.senders.length && !binding.senders.includes(event.origin.sender)) return
  const key = messageKey(event.origin, event.origin.messageId)
  if (event.kind === 'attachment') {
    const row = store.db
      .prepare('SELECT job FROM inbox WHERE key=?')
      .get(digest([binding.id, event.sourceEventKey]))
    if (!row?.job) return
    const job = store.get(String(row.job))
    const material = job.materials.find(
      (m) => m.key === digest([event.sourceEventKey, event.ref]) && m.source === key,
    )
    if (!material || job.bindingId !== binding.id || !sameOwner(job, event.origin) || terminal(job))
      return job.id
    if (event.result.state === 'ready') {
      if (material.name !== event.result.artifact.name) throw Error('attachment_name_mismatch')
      material.artifact = event.result.artifact
      delete material.error
    } else if (!material.artifact) {
      material.error = event.result.reason
      addPart(
        store,
        job,
        { kind: 'text', text: '请补发「' + material.name + '」，其余附件已保留。', notice: true },
        'missing:' + material.key,
      )
    }
    if (job.stage === 'materials') prepareWork(store, job, delay)
    store.save(job, 'attachment.' + event.result.state)
    return job.id
  }
  const original = event.edited ? store.lookup(binding.id, key) : undefined
  const reply = event.origin.replyTo
    ? store.lookup(binding.id, messageKey(event.origin, event.origin.replyTo))
    : undefined
  const target = original ?? reply
  let linked = target ? store.get(target.job) : undefined
  if (linked && !sameOwner(linked, event.origin)) linked = undefined
  let content = event.text.trim()
  const active = store.active(binding.id, event.origin)
  const pref = /^(?:记住我的偏好|remember my preference)\s*[：:]\s*(.+)$/isu.exec(content)
  if (pref || /^(?:查看我的偏好|my preferences)$/iu.test(content)) {
    const j = store.create(binding.id, event.origin)
    j.stage = 'completed'
    j.messages.push({ key, text: content })
    store.save(j, 'preferences')
    if (pref) store.remember(binding.id, 'preference', key, event.origin.sender, pref[1])
    const notes = store
      .memories(binding.id)
      .filter((r) => r.kind === 'preference' && r.subject === event.origin.sender)
    addPart(
      store,
      j,
      {
        kind: 'text',
        text: pref
          ? '已记住你在本会话的偏好。'
          : notes.map((n) => String(n.value)).join('\n') || '尚未记录偏好。',
        notice: false,
      },
      'preference-result',
    )
    j.stage = 'returning'
    store.save(j, 'preferences.reply')
    return j.id
  }
  const typed =
    /^(答|同意|允许本轮|拒绝|answer|allow|allow-round|deny)\s+([a-f0-9]{8})(?:\s+([\s\S]+))?$/iu.exec(
      content,
    )
  const tagged = typed
    ? store.withDecisions(binding.id, event.origin).flatMap((j) =>
        questions(j)
          .filter((q) => decisionCode(j, q) === typed[2].toLowerCase())
          .map((q) => ({ j, q })),
      )
    : []
  if (typed) {
    if (tagged.length !== 1) return
    linked = tagged[0].j
    content = /^(答|answer)$/iu.test(typed[1])
      ? (typed[3] ?? '').trim()
      : allowRound.test(typed[1])
        ? '允许本轮'
        : /^(同意|allow)$/iu.test(typed[1])
          ? '同意'
          : '拒绝'
  }
  if (
    reply?.decision &&
    linked &&
    !questions(linked).some((q) => q.id === reply.decision) &&
    !separate.test(content)
  )
    return linked.id
  if (!linked && !separate.test(content) && event.origin.thread && active.length === 1)
    linked = active[0]
  if (!linked && event.attachments.length) {
    const names = event.attachments.map((a) => a.name)
    const matches = active.filter(
      (j) =>
        j.materials.some((m) => m.error && names.includes(m.name)) ||
        j.messages.some((m) => names.some((n) => m.text.includes(n))),
    )
    if (matches.length === 1) linked = matches[0]
  }
  if (
    !linked &&
    !event.edited &&
    active.length === 1 &&
    (status.test(content) || cancel.test(content) || correction.test(content))
  )
    linked = active[0]
  if (linked && !separate.test(content)) {
    if (status.test(content)) {
      addPart(
        store,
        linked,
        { kind: 'text', text: describeJob(linked), notice: true },
        'status:' + event.key,
        event.origin.messageId,
      )
      store.save(linked, 'status.requested')
      return linked.id
    }
    if (cancel.test(content)) {
      const stopped = chatControl(
        store,
        linked,
        {
          jobId: linked.id,
          bindingId: binding.id,
          actor: event.origin.sender,
          requestId: event.key,
          action: 'cancel',
          expectedRevision: linked.version,
        },
        event.origin.messageId,
      )
      if (stopped.stage !== 'cancelled') return stopped.id
      store.alias(binding.id, key, linked.id)
      addPart(
        store,
        stopped,
        { kind: 'text', text: '已取消未执行的工作。', notice: true },
        'cancel:' + event.key,
        event.origin.messageId,
      )
      store.save(stopped, 'cancel.acknowledged')
      return linked.id
    }
    const retarget = /^(?:改发(?:到|给)|转发到|改为发到|send instead to)\s*(.+?)[。！!]?$/iu.exec(
      content,
    )
    if (retarget) {
      if (linked.stage === 'cancelled') return linked.id
      const label = retarget[1].trim()
      const candidates = store
        .bindings()
        .filter(
          (b) =>
            b.enabled && b.projectId === binding.projectId && (b.id === label || b.label === label),
        )
      const target = /^(?:本群|原群|原会话)$/u.test(label)
        ? binding
        : candidates.length === 1
          ? candidates[0]
          : undefined
      if (target && (target.id === binding.id || binding.destinations?.includes(target.id))) {
        changeDestination(store, linked, target.id, false)
        store.save(linked, 'destination.changed')
      } else {
        ask(store, linked, {
          id: digest([linked.id, event.key, 'recipient']),
          kind: 'recipient',
          text: '收件目标需要项目所有者确认。请在面板选择已绑定的目标会话。',
        })
        store.save(linked, 'destination.requested')
      }
      return linked.id
    }
    const decision = typed
      ? tagged[0]?.q
      : reply?.decision
        ? questions(linked).find((q) => q.id === reply.decision)
        : linked.question
    if (decision && (typed || reply?.decision === decision.id)) {
      if (linked.controlPending) return linked.id
      const action =
        decision.kind === 'clarification' || decision.kind === 'routing'
          ? 'answer'
          : decision.kind === 'delivery'
            ? /^(?:已收到|已送达|received)[。.!！]?$/iu.test(content)
              ? 'delivered'
              : /^(?:未收到|not received)[。.!！]?$/iu.test(content)
                ? 'undelivered'
                : /^(?:核实未收到请补发|已核实未收到|补发|resend)[。.!！]?$/iu.test(content)
                  ? 'resend'
                  : undefined
            : decision.kind === 'conflict'
              ? /^(?:已核对|verified)[。.!！]?$/iu.test(content)
                ? 'reconcile'
                : undefined
              : allow.test(content) || (allowRound.test(content) && decision.allowRound)
                ? 'allow'
                : deny.test(content)
                  ? 'deny'
                  : undefined
      if (action) {
        const delivery =
          decision.kind === 'delivery'
            ? linked.parts.find((p) => p.command.deliveryId === decision.deliveryId)
            : undefined
        const currentDelivery =
          delivery?.command.briefRevision === linked.revision && linked.stage === 'returning'
        if (
          (action === 'undelivered' && currentDelivery) ||
          (action === 'resend' && !currentDelivery)
        )
          return linked.id
        chatControl(
          store,
          linked,
          {
            jobId: linked.id,
            bindingId: binding.id,
            actor: event.origin.sender,
            requestId: event.key,
            expectedRevision: linked.version,
            action,
            ...(action === 'allow' && allowRound.test(content) ? { allowRound: true } : {}),
            decisionId: decision.id,
            deliveryId: decision.deliveryId,
            ...(['answer', 'delivered', 'undelivered', 'resend'].includes(action)
              ? { text: content }
              : {}),
          },
          event.origin.messageId,
        )
        return linked.id
      }
      return linked.id
    }
    if (linked.stage !== 'cancelled') {
      addMessage(store, linked, event, false, delay)
      return linked.id
    }
  }
  // The paired gateway stamped the owner before forwarding; buffered input captured
  // before a cutover still belongs here when it arrives after the binding is disabled.
  const job = store.create(binding.id, event.origin)
  if (
    active.length > 1 &&
    (correction.test(content) ||
      ambiguous.test(content) ||
      (!content && event.attachments.length > 0))
  ) {
    // Keep this incoming message and all of its attachment events durable while the reference is resolved.
    job.question = {
      id: digest([job.id, 'route']),
      kind: 'routing',
      choices: active.slice(0, 8).map((j) => j.id),
      text:
        '这条补充属于哪项工作？\n' +
        active
          .slice(0, 8)
          .map((j, i) => i + 1 + '. ' + j.messages[0]?.text.slice(0, 75))
          .join('\n') +
        '\n0. 新任务',
    }
    addMessage(store, job, event, true, delay)
    ask(store, job, job.question)
    store.save(job, 'routing.question')
  } else if (status.test(content) || cancel.test(content)) {
    job.stage = 'completed'
    store.save(job, 'status')
    const notice = active.length
      ? active
          .slice(0, 8)
          .map((t) => t.messages[0]?.text.slice(0, 40) + ' · ' + describeJob(t))
          .join('\n')
      : '当前会话没有待处理的任务。'
    addPart(
      store,
      job,
      {
        kind: 'text',
        text: notice + (cancel.test(content) && active.length ? '。请引用要取消的任务。' : ''),
        notice: true,
      },
      event.key,
    )
    store.save(job, 'status.requested')
  } else {
    addMessage(store, job, event, true, delay)
    if (event.attachments.length) {
      addPart(
        store,
        job,
        { kind: 'text', text: '已接单，正在准备附件。', notice: true },
        'accepted',
      )
      store.save(job, 'notice.queued')
    }
  }
  return job.id
}

/** Gateway cursors acknowledge committed input, even when a disabled binding receives an unrelated new message. */
export function ingest(
  store: CoordinatorLedger,
  source: string,
  seq: number,
  value: unknown,
  delay = 600,
) {
  const event = gatewayEventSchema.parse(value),
    key = digest([event.bindingId, event.key]),
    hash = digest(event)
  if (!Number.isSafeInteger(seq) || seq < 1) throw Error('invalid_cursor')
  return store.tx(() => {
    const cursor = store.cursor(source)
    const old = store.db.prepare('SELECT digest,job FROM inbox WHERE key=?').get(key)
    if (old && old.digest !== hash) throw Error('gateway_event_conflict')
    if (seq <= cursor) {
      if (
        store.db.prepare('SELECT key FROM offsets WHERE source=? AND seq=?').get(source, seq)
          ?.key !== key
      )
        throw Error('gateway_cursor_conflict')
      store.measure(event.bindingId, old?.job ? String(old.job) : undefined, 'input_replays', 1)
      return { cursor, jobId: old?.job ? String(old.job) : undefined, duplicate: true }
    }
    if (seq !== cursor + 1) throw Error('gateway_cursor_gap')
    const binding = store.binding(event.bindingId)
    if (!binding) throw Error('binding_missing')
    const jobId = old
      ? old.job
        ? String(old.job)
        : undefined
      : receive(store, binding, event, delay)
    if (old) store.measure(binding.id, jobId, 'input_replays', 1)
    if (!old && jobId && event.kind === 'message' && event.capturedAt !== undefined)
      store.measure(binding.id, jobId, 'receipt_ms', store.now() - event.capturedAt)
    if (!old)
      store.db
        .prepare('INSERT INTO inbox VALUES(?,?,?,?)')
        .run(key, hash, jobId ?? null, JSON.stringify(event))
    store.db.prepare('INSERT INTO offsets VALUES(?,?,?)').run(source, seq, key)
    store.advance(source, seq)
    return { cursor: seq, jobId, duplicate: !!old }
  })
}

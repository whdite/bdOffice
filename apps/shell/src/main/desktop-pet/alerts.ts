import { randomUUID } from 'node:crypto'
import type { AssistantTaskView } from '../../shared/assistant-task-api'
import type { PetNotice, PetNoticeKind } from '../../shared/desktop-pet-api'

type Alert = {
  id: string
  kind: PetNoticeKind
  taskId?: string
  botId?: string
  domain?: string
  work?: PetNotice['work']
}

const priority: Record<PetNoticeKind, number> = {
  reply: 6,
  attention: 5,
  blocked: 4,
  reminder: 3,
  message: 2,
  bot: 2,
  task: 1,
  working: 0,
}

function alertKind(task: AssistantTaskView): PetNoticeKind | undefined {
  switch (task.state) {
    case 'waiting_user':
      return task.confirmation?.kind === 'clarification' ? 'reply' : 'attention'
    case 'completed':
      if (task.resolution?.revision === task.revision && task.resolution.taskId === task.id) {
        if (task.resolution.pendingFiles.length) return 'blocked'
        if (task.entry === 'workspace' && !task.resolution.savedFiles.length && !task.steps.length)
          return 'message'
      }
      return 'task'
    case 'failed':
    case 'interrupted':
      return 'blocked'
    case 'running':
    case 'paused':
    case 'preparing':
    case 'verifying':
      return 'working'
  }
}

function taskActivity(task: AssistantTaskView): PetNotice['work'] {
  if (task.state === 'verifying') return 'verify'
  if (task.state === 'paused') return 'pause'
  const step = task.steps.at(-1)
  if (!step || !['prepared', 'executing'].includes(step.state)) return 'think'
  return /write|edit|save|create|export|modify|update|format|insert|delete|generate/iu.test(
    step.label,
  )
    ? 'write'
    : 'read'
}

/** Keep only routing handles. The durable inbox and read state live in Office. */
export class PetAlerts {
  private readonly entries = new Map<string, Alert>()

  get current() {
    let top: Alert | undefined
    for (const entry of this.entries.values())
      if (!top || priority[entry.kind] >= priority[top.kind]) top = entry
    return top
  }

  get count() {
    return Math.max(1, [...this.entries.values()].filter((e) => e.kind !== 'working').length)
  }

  private put(key: string, entry: Omit<Alert, 'id'>) {
    this.entries.delete(key)
    this.entries.set(key, { ...entry, id: randomUUID() })
    if (this.entries.size > 32) {
      let lowest: string | undefined
      for (const [k, e] of this.entries)
        if (lowest === undefined || priority[e.kind] < priority[this.entries.get(lowest)!.kind])
          lowest = k
      if (lowest) this.entries.delete(lowest)
    }
  }

  task(task: AssistantTaskView, domain?: string) {
    const key = 'task:' + task.id
    const kind = alertKind(task)
    if (!kind) return this.entries.delete(key)
    const work = kind === 'working' ? taskActivity(task) : undefined
    const prior = this.entries.get(key)
    if (prior?.kind === kind) {
      if (prior.work === work) return false
      prior.work = work
      return true
    }
    this.put(key, { kind, taskId: task.id, domain, work })
    return true
  }

  bot(botId: string, reminder: boolean, domain?: string) {
    const kind = reminder ? 'reminder' : 'bot'
    this.put(kind + ':' + botId, { kind, botId, domain })
  }

  consume(id: string) {
    for (const [key, alert] of this.entries) if (alert.id === id) this.entries.delete(key)
  }

  clearBot() {
    for (const [key, alert] of this.entries) if (alert.botId) this.entries.delete(key)
  }
  clear() {
    this.entries.clear()
  }
}

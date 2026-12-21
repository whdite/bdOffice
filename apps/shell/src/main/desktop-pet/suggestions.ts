import { randomUUID } from 'node:crypto'
import type { AssistantTaskView } from '../../shared/assistant-task-api'
import type { PetSuggestion } from '../../shared/desktop-pet-api'

export type PetDeadline = { id: string; revision: number; title: string; remindAt: number }
export interface PetDocumentState {
  instanceId: number
  name: string
  dirty: boolean
  path?: string
}
type Hint = PetSuggestion & {
  key: string
  documentId?: number
  taskId?: string
  itemId?: string
  revision?: number
}
const minute = 60_000
export function needsFollowUp(task: AssistantTaskView, now: number) {
  return (
    task.updatedAt <= now - 2 * minute &&
    task.updatedAt >= now - 48 * 60 * minute &&
    (task.state === 'interrupted' ||
      task.state === 'failed' ||
      (task.state === 'completed' &&
        task.resolution?.revision === task.revision &&
        task.resolution.taskId === task.id &&
        task.resolution.pendingFiles.length > 0))
  )
}

/** Passive signals use timestamps and flags only. Document bodies are captured on demand. */
export class PetSuggestions {
  private dirty?: { key: string; since: number }
  private quiet = new Map<string, number>()
  private hint?: Hint
  private lastAccepted = 0
  private lastShown = 0
  get current() {
    return this.hint
  }
  clear() {
    this.quiet.clear()
    this.hint = undefined
    this.dirty = undefined
    this.lastAccepted = 0
    this.lastShown = 0
  }
  dismiss(id: string, now = Date.now()) {
    if (this.hint?.id !== id) throw new Error('pet_stale_suggestion')
    this.quiet.set(this.hint.key, now + 45 * minute)
    this.lastAccepted = now
    this.hint = undefined
  }
  refresh(
    now: number,
    doc: PetDocumentState | undefined,
    due: PetDeadline | undefined,
    recent: AssistantTaskView | undefined,
  ) {
    const key = doc?.dirty ? 'document:' + doc.instanceId + ':' + (doc.path ?? '') : undefined
    if (this.dirty?.key !== key) this.dirty = key ? { key, since: now } : undefined
    for (const [k, until] of this.quiet) if (until <= now) this.quiet.delete(k)
    const candidates: Omit<Hint, 'id'>[] = []
    if (due && due.remindAt > now && due.remindAt <= now + 30 * minute)
      candidates.push({
        key: 'due:' + due.id + ':' + due.remindAt,
        kind: 'due',
        itemId: due.id,
        revision: due.revision,
        label: due.title.slice(0, 80),
        dueAt: due.remindAt,
      })
    if (this.dirty && doc && now - this.dirty.since >= 4 * minute)
      candidates.push({
        key: this.dirty.key,
        kind: 'document',
        documentId: doc.instanceId,
        label: doc.name.slice(0, 80),
      })
    if (recent && needsFollowUp(recent, now))
      candidates.push({
        key: 'followUp:' + recent.id + ':' + recent.revision,
        kind: 'followUp',
        taskId: recent.id,
        revision: recent.revision,
        label: recent.title.slice(0, 80),
      })
    const previous = this.hint
    if (previous && now - this.lastShown > 2 * minute) this.dismiss(previous.id, now)
    const best = candidates.find((c) => !this.quiet.has(c.key))
    if (!best || (this.lastAccepted && now - this.lastAccepted < minute && best.kind !== 'due'))
      this.hint = undefined
    else if (best.key !== this.hint?.key) {
      this.hint = { ...best, id: randomUUID() }
      this.lastShown = now
    } else this.hint = { ...best, id: this.hint.id }
    return this.hint?.id !== previous?.id || this.hint?.label !== previous?.label
  }
  view(open: boolean): PetSuggestion | undefined {
    const item = this.hint
    if (!item) return
    return {
      id: item.id,
      kind: item.kind,
      ...(open ? { label: item.label, dueAt: item.dueAt } : {}),
    }
  }
}

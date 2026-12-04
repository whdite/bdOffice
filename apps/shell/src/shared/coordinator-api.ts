import type { Binding, Origin, DeliveryReceipt } from '@bigdogoffice/office-coordinator/protocol'
import type { ControlInput, CoordinatorLedger } from '@bigdogoffice/office-coordinator'
export type CoordinatorPilotReport = ReturnType<CoordinatorLedger['pilot']>
export interface CoordinatorTaskRow {
  id: string
  bindingId: string
  title: string
  status: string
  origin: Origin
  sourceLabel: string
  preview: string
  unread: number
  through: number
  stage: string
  revision: number
  version: number
  question?: { id: string; kind: string; text: string; allowRound?: boolean }
  destination: string
  targets: Array<{ id: string; label: string }>
  recipientRequest?: { id: string; text: string }
  children: { taskId?: string; state?: string }[]
  parts: {
    command: {
      deliveryId: string
      briefRevision: number
      part: { kind: 'text' | 'file'; notice?: boolean; artifact?: { name: string } }
    }
    receipt?: DeliveryReceipt
    supersededBy?: string
    reviewed?: boolean
  }[]
  updatedAt: number
}
export interface CoordinatorCatalogRow {
  connection: string
  platform: string
  chat: string
  tenant: string
  name: string
  owner?: string
  kind: string
}
export interface MessageActivity {
  active: number
  unread: number
  latest: number
}
export interface CoordinatorApi {
  activity(): Promise<MessageActivity & { enabled: boolean }>
  markMessagesRead(through: number, jobId?: string, from?: number): Promise<MessageActivity>
  messages(
    jobId: string,
    before?: number,
  ): Promise<{
    items: Array<{ cursor: number; ticket: number; text: string; files: string[] }>
    before: number | null
  }>
  state(): Promise<{
    enabled: boolean
    online: boolean
    bindings: Binding[]
    project?: { id: string; name: string }
  }>
  enable(): Promise<void>
  gateway(): Promise<void>
  catalog(): Promise<CoordinatorCatalogRow[]>
  bind(input: {
    address: Binding['address']
    label: string
    senders: string[]
    enabled: boolean
    id?: string
    destinations?: string[]
  }): Promise<Binding>
  tasks(): Promise<CoordinatorTaskRow[]>
  pilot(bindingId: string, jobId?: string): Promise<CoordinatorPilotReport>
  history(input: { id: string; offset?: number; version?: number }): Promise<{
    version: number
    offset: number
    next: number | null
    entries: {
      kind: 'brief' | 'file' | 'delivery' | 'decision'
      label: string
      version?: number
      hash?: string
      state?: string
      receipt?: string
    }[]
  }>
  control(input: Omit<ControlInput, 'actor'>): Promise<unknown>
  memory(input: {
    bindingId: string
    source: string
    kind: 'project' | 'preference' | 'evidence'
    subject: string
    value: string | null
  }): Promise<unknown>
  memories(bindingId: string): Promise<
    {
      kind: 'project' | 'preference' | 'evidence'
      source: string
      subject: string
      value: string
    }[]
  >
  metrics(
    bindingId: string,
  ): Promise<Record<string, { count: number; total: number; p50: number; p95: number }>>
}
export const COORDINATOR_CHANNEL = 'office-coordinator:panel'

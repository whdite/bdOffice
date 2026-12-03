import type { DatabaseSync } from 'node:sqlite'
import type { Child, Part } from './ledger'
import { deliveryReceiptSchema, type DeliveryReceipt } from './protocol'

function sendObservations() {
  return {
    lastIds: new Set<string>(),
    chunks: 0,
    duplicates: 0,
    identified: 0,
    channelMs: 0,
    measured: false,
  }
}

function observeSend(summary: ReturnType<typeof sendObservations>, receipt: DeliveryReceipt) {
  if (receipt.state === 'confirmed' && receipt.platformId) summary.lastIds.add(receipt.platformId)
  summary.channelMs = Math.max(summary.channelMs, receipt.transportMs ?? 0)
  if (!receipt.effects) return
  // A multipart text intentionally has one acknowledgement per chunk. Different
  // snapshots describe the same send, so their cumulative counters must never be added.
  const { confirmed, duplicates, unattributed } = receipt.effects
  summary.measured = true
  summary.chunks = Math.max(summary.chunks, confirmed - duplicates)
  summary.duplicates = Math.max(summary.duplicates, duplicates)
  summary.identified = Math.max(summary.identified, confirmed - unattributed)
}

/** Read the latest durable receipts without dispatching any Office or channel work. */
export function pilotReport(db: DatabaseSync, binding: string, jobId?: string) {
  const params = jobId ? [binding, jobId] : [binding]
  const samples = db
    .prepare(
      "SELECT kind,sum(value) n FROM measurements WHERE scope=? AND kind IN ('human_decisions','model_ms','communication_model_ms','core_turns','communication_turns')" +
        (jobId ? ' AND job=?' : '') +
        ' GROUP BY kind',
    )
    .all(...params)
  const totals = new Map(samples.map((row) => [String(row.kind), Number(row.n)]))
  const result = {
    jobs: 0,
    humanDecisions: totals.get('human_decisions') ?? 0,
    confirmedWrites: 0,
    duplicateWrites: 0,
    confirmedSends: 0,
    duplicateSends: 0,
    modelTurns: (totals.get('core_turns') ?? 0) + (totals.get('communication_turns') ?? 0),
    modelMs: (totals.get('model_ms') ?? 0) + (totals.get('communication_model_ms') ?? 0),
    toolMs: 0,
    channelMs: 0,
    unmeasuredModelCalls: 0,
    recoveredAdmissions: 0,
    recoveredWrites: 0,
    recoveredDeliveries: 0,
    pendingWrites: 0,
    pendingDeliveries: 0,
    pendingWithoutStepCount: 0,
    incompleteEvidence: 0,
  }
  const late = new Map<string, ReturnType<typeof sendObservations>>()
  const lateRows = db
    .prepare(
      "SELECT c.target,l.receipt FROM late_receipts l JOIN commands c ON c.id=l.command JOIN jobs j ON j.id=c.job WHERE c.kind='send' AND j.scope=?" +
        (jobId ? ' AND j.id=?' : ''),
    )
    .iterate(...params)
  for (const row of lateRows) {
    const parsed = deliveryReceiptSchema.safeParse(JSON.parse(String(row.receipt)))
    if (!parsed.success || parsed.data.deliveryId !== row.target) continue
    const id = parsed.data.deliveryId,
      summary = late.get(id) ?? sendObservations()
    observeSend(summary, parsed.data)
    late.set(id, summary)
  }
  const jobs = db
    .prepare(
      "SELECT json_extract(data,'$.children') children,json_extract(data,'$.parts') parts FROM jobs WHERE scope=?" +
        (jobId ? ' AND id=?' : ''),
    )
    .iterate(...params)
  for (const row of jobs) {
    result.jobs++
    for (const child of JSON.parse(String(row.children)) as Child[]) {
      if (child.recoveredAdmission) result.recoveredAdmissions++
      const receipt = child.receipt
      if (!receipt) continue
      result.modelTurns += receipt.modelTurns ?? 0
      const stats = receipt.effects
      if (!stats) {
        result.unmeasuredModelCalls += receipt.modelTurns ?? 0
        if (['completed', 'cancelled', 'interrupted', 'failed', 'paused'].includes(receipt.state))
          result.incompleteEvidence++
        if (receipt.state === 'interrupted' && receipt.reason === 'outcome_unknown')
          result.pendingWithoutStepCount++
        continue
      }
      result.confirmedWrites += stats.confirmed
      result.duplicateWrites += stats.duplicates
      result.modelMs += stats.modelMs ?? 0
      result.toolMs += stats.toolMs ?? 0
      result.unmeasuredModelCalls +=
        stats.unmeasuredModelCalls ?? (stats.modelMs === undefined ? (receipt.modelTurns ?? 0) : 0)
      result.recoveredWrites += stats.recovered
      result.pendingWrites += stats.pending
      result.incompleteEvidence += stats.unattributed
    }
    for (const part of JSON.parse(String(row.parts)) as Part[]) {
      if (part.command.part.kind === 'text' && part.command.part.notice) continue
      if (part.recovered) result.recoveredDeliveries++
      if (part.receipt?.state === 'unknown' && !part.reviewed && !part.supersededBy)
        result.pendingDeliveries++
      const summary = late.get(part.command.deliveryId) ?? sendObservations()
      if (part.receipt) observeSend(summary, part.receipt)
      const duplicates = Math.max(summary.duplicates, summary.lastIds.size - 1)
      const confirmed = Math.max(summary.chunks, summary.lastIds.size ? 1 : 0) + duplicates
      result.channelMs += summary.channelMs
      result.confirmedSends += confirmed
      result.duplicateSends += duplicates
      if (summary.measured) {
        if (confirmed > Math.max(summary.lastIds.size, summary.identified))
          result.incompleteEvidence++
      } else if (summary.lastIds.size || (part.receipt?.state === 'confirmed' && !part.reviewed)) {
        result.incompleteEvidence++
      }
    }
  }
  return result
}

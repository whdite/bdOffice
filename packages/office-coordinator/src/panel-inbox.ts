import { describeJob } from './dispatch'
import type { CoordinatorLedger, Job } from './ledger'
import type { Binding } from './protocol'

export function panelTask(j: Job, bindings: Binding[]) {
  const binding = bindings.find((b) => b.id === j.bindingId)
  return {
    id: j.id,
    bindingId: j.bindingId,
    origin: j.origin,
    sourceLabel: binding?.label || j.origin.chat,
    title: j.messages[0]?.text.trim().slice(0, 140) || j.materials[0]?.name || '通信任务',
    stage: j.stage,
    status: describeJob(j),
    revision: j.revision,
    version: j.version,
    question: j.question ?? j.recipientRequest,
    recipientRequest: j.recipientRequest,
    destination: j.destination?.bindingId ?? j.bindingId,
    targets: bindings
      .filter((b) => b.enabled && b.projectId === binding?.projectId)
      .map((b) => ({ id: b.id, label: b.label })),
    parts: j.parts.filter(
      (p) => p.command.briefRevision === j.revision || p.question || p.reviewed,
    ),
    children: j.children.map((c) => ({ taskId: c.receipt?.taskId, state: c.receipt?.state })),
    updatedAt: j.updatedAt,
  }
}

export function messageActivity(ledger: CoordinatorLedger) {
  const row = ledger.db
    .prepare(
      `SELECT count(*) unread, coalesce((SELECT seq FROM sqlite_sequence WHERE name='panel_unread'),0) latest,
    (SELECT count(*) FROM jobs WHERE json_extract(data,'$.stage') NOT IN ('completed','failed','cancelled')) active
    FROM panel_unread`,
    )
    .get()!
  return { unread: Number(row.unread), latest: Number(row.latest), active: Number(row.active) }
}

export function markMessagesRead(
  ledger: CoordinatorLedger,
  through: number,
  jobId?: string,
  from = 1,
) {
  return ledger.tx(() => {
    if (jobId) {
      ledger.db
        .prepare(
          'DELETE FROM panel_unread WHERE seq BETWEEN ? AND ? AND message IN (SELECT key FROM inbox WHERE job=?)',
        )
        .run(from, through, jobId)
    } else {
      ledger.db.prepare('DELETE FROM panel_unread WHERE seq<=?').run(through)
    }
    return messageActivity(ledger)
  })
}

export function panelMessages(ledger: CoordinatorLedger, jobId: string, before?: number) {
  const rows = ledger.db
    .prepare(
      `
    SELECT i.rowid cursor, coalesce(u.seq,0) ticket, json_extract(i.event,'$.text') text,
      (SELECT json_group_array(json_extract(value,'$.name')) FROM json_each(i.event,'$.attachments')) files
    FROM inbox i LEFT JOIN panel_unread u ON u.message=i.key
    WHERE i.job=? AND json_extract(i.event,'$.kind')='message' AND i.rowid<?
    ORDER BY i.rowid DESC LIMIT 6
  `,
    )
    .all(jobId, before ?? Number.MAX_SAFE_INTEGER)
  const items = rows.slice(0, 5).map((r) => ({
    cursor: Number(r.cursor),
    ticket: Number(r.ticket),
    text: String(r.text),
    files: JSON.parse(String(r.files)) as string[],
  }))
  return { items, before: rows.length > items.length ? items.at(-1)!.cursor : null }
}

export function listPanelTasks(ledger: CoordinatorLedger) {
  const bindings = ledger.bindings()
  const rows = ledger.db
    .prepare(
      `
    WITH pending AS (
      SELECT i.job, count(*) unread, max(u.seq) through FROM panel_unread u
      JOIN inbox i ON i.key=u.message GROUP BY i.job
    )
    SELECT j.data, p.unread, p.through, (
      SELECT substr(coalesce(nullif(trim(json_extract(event,'$.text')),''),json_extract(event,'$.attachments[0].name')),1,160)
      FROM inbox WHERE job=j.id AND json_extract(event,'$.kind')='message' ORDER BY rowid DESC LIMIT 1
    ) preview FROM jobs j LEFT JOIN pending p ON p.job=j.id
    ORDER BY p.through DESC, j.updated DESC, j.rowid DESC LIMIT 100
  `,
    )
    .all()
  return rows.map((row) => {
    const j = JSON.parse(String(row.data)) as Job
    return {
      ...panelTask(j, bindings),
      unread: Number(row.unread ?? 0),
      through: Number(row.through ?? 0),
      preview: String(row.preview ?? ''),
    }
  })
}

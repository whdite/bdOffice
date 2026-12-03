import { mkdir } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import { ArtifactStore } from './artifacts'
import { applyControl, describeJob, ingest, questions } from './dispatch'
import { CoordinatorEngine, type EngineOptions } from './engine'
import { localCall, localServer } from './ipc'
import { CoordinatorLedger } from './ledger'
import { coordinatorHome } from './local'
import { OfficeMcpClient } from './office-client'
import { OarPlanner } from './planner'
import { bindingSchema, digest, gatewayEventSchema, id, type SendCommand } from './protocol'

const controlSchema = z
  .object({
    jobId: id,
    bindingId: id,
    requestId: id,
    expectedRevision: z.number().int().nonnegative(),
    actor: id,
    action: z.enum([
      'answer',
      'allow',
      'deny',
      'pause',
      'resume',
      'cancel',
      'retry',
      'reconcile',
      'amend',
      'delivered',
      'undelivered',
      'resend',
      'retarget',
    ]),
    decisionId: id.optional(),
    text: z.string().trim().min(1).max(32000).optional(),
    deliveryId: id.optional(),
    destinationId: id.optional(),
    allowRound: z.boolean().optional(),
  })
  .strict()

export async function startCoordinator(
  home = coordinatorHome(),
  ports: Partial<EngineOptions> = {},
) {
  await mkdir(home, { recursive: true, mode: 0o700 })
  const ledger = new CoordinatorLedger(join(home, 'coordinator.sqlite')),
    blobs = new ArtifactStore(join(home, 'artifacts'))
  const engine = new CoordinatorEngine(ledger, {
    office: new OfficeMcpClient(home),
    planner: new OarPlanner(home),
    gateway: {
      draft: (input, signal) => localCall(home, 'gateway', 'gateway', 'draft', input, signal),
      get: (bindingId, deliveryId, signal) =>
        localCall(home, 'gateway', 'gateway', 'delivery/get', { bindingId, deliveryId }, signal),
      send: (command, signal) =>
        localCall(home, 'gateway', 'gateway', 'delivery/send', command, signal),
    },
    verifyArtifact: (scope, artifact) => blobs.verifiedPath(scope, artifact),
    storeBrief: (scope, text) =>
      blobs.put(
        scope,
        '完整委托说明.md',
        (async function* () {
          yield Buffer.from(text, 'utf8')
        })(),
      ),
    ...ports,
  })
  let shutdown: () => Promise<void>
  try {
    shutdown = await localServer(
      home,
      'host',
      ['office', 'gateway', 'panel'],
      async (role, path, input) => {
        if (path === 'health') return { running: true, protocol: 1, pid: process.pid }
        if (path === 'binding' && (role === 'office' || role === 'panel')) {
          const q = z.object({ bindingId: id }).parse(input),
            b = ledger.binding(q.bindingId)
          if (!b) throw Error('binding_missing')
          return b
        }
        if (path === 'bindings' && (role === 'panel' || role === 'gateway'))
          return ledger.bindings()
        if (role === 'panel') {
          if (path === 'activity')
            return Number(
              ledger.db
                .prepare(
                  "SELECT count(*) n FROM jobs WHERE json_extract(data,'$.stage') NOT IN ('completed','failed','cancelled')",
                )
                .get()?.n ?? 0,
            )
          if (path === 'bind') {
            const binding = ledger.bind(bindingSchema.parse(input))
            try {
              await localCall(home, 'gateway', 'gateway', 'bindings/refresh', {})
            } catch (error) {
              if (!['ENOENT', 'ECONNREFUSED'].includes((error as NodeJS.ErrnoException).code ?? ''))
                throw error
            }
            return binding
          }
          if (path === 'catalog') return localCall(home, 'gateway', 'gateway', 'catalog', {})
          if (path === 'list')
            return ledger.list().map((j) => ({
              id: j.id,
              bindingId: j.bindingId,
              origin: j.origin,
              stage: j.stage,
              title: j.messages[0]?.text.slice(0, 140) || '任务状态',
              status: describeJob(j),
              revision: j.revision,
              version: j.version,
              question: j.question ?? j.recipientRequest,
              recipientRequest: j.recipientRequest,
              destination: j.destination?.bindingId ?? j.bindingId,
              targets: ledger
                .bindings()
                .filter((b) => b.enabled && b.projectId === ledger.binding(j.bindingId)?.projectId)
                .map((b) => ({ id: b.id, label: b.label })),
              parts: j.parts.filter(
                (p) => p.command.briefRevision === j.revision || p.question || p.reviewed,
              ),
              children: j.children.map((c) => ({
                taskId: c.receipt?.taskId,
                state: c.receipt?.state,
              })),
              updatedAt: j.updatedAt,
            }))
          if (path === 'detail') {
            const q = z
              .object({ id, after: z.number().int().nonnegative().default(0) })
              .parse(input)
            return { job: ledger.get(q.id), events: ledger.events(q.id, q.after) }
          }
          if (path === 'history') {
            const q = z
              .object({
                id,
                offset: z.number().int().nonnegative().default(0),
                version: z.number().int().optional(),
              })
              .parse(input)
            const job = ledger.get(q.id),
              entries: Array<{
                kind: string
                label: string
                version?: number
                hash?: string
                receipt?: string
                state?: string
              }> = []
            for (const m of job.messages) entries.push({ kind: 'brief', label: m.text })
            for (const child of job.children)
              for (const a of child.receipt?.artifacts ?? [])
                entries.push({
                  kind: 'file',
                  version: child.revision,
                  label: a.name,
                  hash: a.sha256,
                  receipt: a.evidence,
                })
            for (const part of job.parts) {
              const sent = part.command
              if (sent.part.kind === 'text' && sent.part.notice) continue
              entries.push({
                kind: 'delivery',
                version: sent.briefRevision,
                label:
                  (sent.part.kind === 'file' ? sent.part.artifact.name : '回复正文') +
                  ' → ' +
                  sent.address.chat,
                state: part.receipt?.state ?? 'pending',
                receipt: part.receipt?.platformId ?? sent.deliveryId,
              })
            }
            for (const e of ledger.db
              .prepare("SELECT kind FROM events WHERE job=? AND kind LIKE 'control.%' ORDER BY seq")
              .all(q.id))
              entries.push({ kind: 'decision', label: String(e.kind).slice(8) })
            const offset = q.version === job.version ? q.offset : 0,
              page = entries.slice(offset, offset + 24)
            return {
              version: job.version,
              offset,
              entries: page,
              next: offset + page.length < entries.length ? offset + page.length : null,
            }
          }
          if (path === 'control') {
            const c = controlSchema.parse(input)
            const j = applyControl(ledger, c, true)
            engine.pump()
            return j
          }
          if (path === 'metrics' || path === 'memories') {
            const q = z.object({ bindingId: id }).parse(input)
            return path === 'metrics' ? ledger.metrics(q.bindingId) : ledger.memories(q.bindingId)
          }
          if (path === 'pilot') {
            const q = z.object({ bindingId: id, jobId: id.optional() }).strict().parse(input)
            return ledger.pilot(q.bindingId, q.jobId)
          }
          if (path === 'memory') {
            const n = z
              .object({
                bindingId: id,
                source: id,
                kind: z.enum(['project', 'preference', 'evidence']),
                subject: id,
                value: z.string().max(2000).nullable(),
              })
              .strict()
              .parse(input)
            if (!ledger.binding(n.bindingId)) throw Error('binding_missing')
            if (n.value === null) ledger.forget(n.bindingId, n.kind, n.source)
            else if (n.kind === 'evidence') throw Error('verified_evidence_is_host_owned')
            else ledger.remember(n.bindingId, n.kind, n.source, n.subject, n.value)
            return { saved: true }
          }
        }
        if (role === 'gateway') {
          if (path === 'routes') {
            const version = Number(ledger.db.prepare('SELECT max(seq) n FROM events').get()?.n ?? 0)
            const previous = z
              .object({ version: z.number().int().nonnegative().optional() })
              .parse(input).version
            return previous === version
              ? { version }
              : {
                  version,
                  active: ledger.db
                    .prepare(
                      "SELECT id FROM jobs WHERE json_extract(data,'$.stage') NOT IN ('completed','failed','cancelled') OR json_extract(data,'$.question') IS NOT NULL OR EXISTS (SELECT 1 FROM json_each(jobs.data,'$.parts') p WHERE json_extract(p.value,'$.question') IS NOT NULL AND json_extract(p.value,'$.supersededBy') IS NULL)",
                    )
                    .all()
                    .map((r) => String(r.id)),
                }
          }
          if (path === 'cursor')
            return { cursor: ledger.cursor(z.object({ source: id }).parse(input).source) }
          if (path === 'ingest') {
            const { source, seq, event } = z
              .object({ source: id, seq: z.number().int().positive(), event: gatewayEventSchema })
              .strict()
              .parse(input)
            if (event.kind === 'attachment' && event.result.state === 'ready')
              await blobs.verifiedPath(event.bindingId, event.result.artifact)
            const result = ingest(ledger, source, seq, event)
            engine.pump()
            return result
          }
          if (path === 'delivery/authorized') {
            const c = input as SendCommand
            const j = ledger.get(id.parse(c.parentTaskId)),
              p = j.parts.find((v) => v.command.deliveryId === c.deliveryId)
            const target = c.targetBindingId ? ledger.binding(c.targetBindingId) : undefined
            const source = ledger.binding(j.bindingId)
            if (!source || (source.senders.length && !source.senders.includes(j.origin.sender)))
              return { allowed: false, reason: 'sender_removed' }
            if (
              c.targetBindingId &&
              (!target?.enabled ||
                target.projectId !== source.projectId ||
                j.destination?.bindingId !== target.id ||
                (!j.destination.approvedByOwner && !source.destinations?.includes(target.id)) ||
                digest(target.address) !== digest(c.address))
            )
              return { allowed: false, reason: 'recipient_changed' }
            return {
              allowed:
                !!p &&
                digest(p.command) === digest(c) &&
                j.revision === c.briefRevision &&
                j.bindingId === c.bindingId &&
                !p.supersededBy &&
                !p.reviewed &&
                (j.stage !== 'cancelled' || p.terminalNotice) &&
                (!p.decision || questions(j).some((q) => q.id === p.decision)) &&
                ((c.part.kind === 'text' && c.part.notice) ||
                  (j.stage === 'returning' && !j.recipientRequest)),
            }
          }
        }
        throw Error('local_role_forbidden')
      },
    )
  } catch (err) {
    ledger.close()
    throw err
  }
  engine.start()
  return {
    ledger,
    engine,
    close: async () => {
      await shutdown()
      await engine.stop()
      ledger.close()
    },
  }
}

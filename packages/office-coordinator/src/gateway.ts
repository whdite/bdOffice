import { randomUUID } from 'node:crypto'
import type { DatabaseSync } from 'node:sqlite'
import { mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { spawn } from 'node:child_process'
import { ArtifactStore } from './artifacts'
import { coordinatorHome } from './local'
import { localCall, localServer } from './ipc'
import { draftReply } from './planner'
import { z } from 'zod'
import { id, originSchema, text, receiptForClient } from './protocol'
import {
  bindingSchema,
  digest,
  fileName,
  roomKey,
  sendSchema,
  type Binding,
  type Origin,
  type MessageEvent,
  type GatewayEvent,
  type SendCommand,
  type DeliveryReceipt,
} from './protocol'

export interface Incoming {
  agent: string
  platform: string
  connection: string
  account?: string
  chat: string
  thread?: string
  localChat: string
  messageId: string
  sender: string
  replyTo?: string
  text: string
  attachments: { ref: string; name: string }[]
  editRevision?: string
}
export interface GatewayIO {
  db: DatabaseSync
  catalog(): unknown
  history?(localChat: string): unknown
  contact?(source: Incoming): { name?: string; note?: string } | undefined
  destination?(binding: Binding): { agent: string; chat: string } | undefined
  evidence?(
    partId: string,
  ): (Omit<DeliveryReceipt, 'deliveryId'> & { confirmedCopies?: number }) | undefined
  download(connection: string, ref: string, name: string, path: string): Promise<void>
  send(input: {
    chat: string
    agent: string
    reply?: string
    part: { text: string; file?: string; name?: string; notice: boolean }
    deliveryId: string
  }): Promise<{ state: 'sent' | 'uncertain'; platformId?: string; degraded?: readonly string[] }>
  textLimit(connection: string): number
}
interface Capture {
  binding: Binding
  incoming: Incoming
  capturedAt?: number
}
const tables = `
CREATE TABLE IF NOT EXISTS office_route_cache(id TEXT PRIMARY KEY, room TEXT NOT NULL, data TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS office_routed_messages(message_id TEXT PRIMARY KEY,binding TEXT NOT NULL,data TEXT NOT NULL,admitted INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS office_gateway_meta(key TEXT PRIMARY KEY,value TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS office_gateway_events(seq INTEGER PRIMARY KEY,key TEXT NOT NULL UNIQUE,event TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS office_gateway_files(key TEXT PRIMARY KEY,binding TEXT NOT NULL,source TEXT NOT NULL,ref TEXT NOT NULL,name TEXT NOT NULL,origin TEXT NOT NULL,due INTEGER NOT NULL,done INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS office_gateway_sources(key TEXT PRIMARY KEY,kind TEXT NOT NULL,content TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS office_gateway_sends(id TEXT PRIMARY KEY,binding TEXT NOT NULL,payload TEXT NOT NULL,digest TEXT NOT NULL,receipt TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS office_gateway_chunks(id TEXT NOT NULL,idx INTEGER NOT NULL,payload TEXT NOT NULL,state TEXT NOT NULL,receipt TEXT,PRIMARY KEY(id,idx));
CREATE TABLE IF NOT EXISTS office_gateway_timings(id TEXT PRIMARY KEY,elapsed INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS office_gateway_aliases(binding TEXT NOT NULL,room TEXT NOT NULL,platform TEXT NOT NULL,local_chat TEXT NOT NULL,local_message TEXT NOT NULL,PRIMARY KEY(room,platform));
CREATE TABLE IF NOT EXISTS office_parent_refs(room TEXT NOT NULL,platform TEXT NOT NULL,job TEXT NOT NULL,PRIMARY KEY(room,platform));
CREATE TABLE IF NOT EXISTS office_active_parents(job TEXT PRIMARY KEY);
`
/** The installed bot account is the tenant namespace on adapters without a tenant ID. */
export function gatewayTenant(account: string, platform: string) {
  return platform + ':' + account
}
function portable(name: string) {
  const n = basename(name.replaceAll('\\', '/'))
    // eslint-disable-next-line no-control-regex -- incoming filenames must be portable.
    .replace(/[<>:"/\\|?*\x00-\x1f]/gu, '_')
    .slice(0, 176)
    .trim()
    .replace(/[. ]+$/u, '')
  return fileName.safeParse(n).success ? n : 'attachment-' + digest(name).slice(0, 10)
}
type Caller = <T>(route: string, body: unknown) => Promise<T>
export class ManagedGateway {
  private readonly blobs: ArtifactStore
  private timer?: ReturnType<typeof setInterval>
  private stopServer?: () => Promise<void>
  private closing = false
  private routingFingerprint?: string
  private sync?: Promise<void>
  private bindingReads: Promise<void> = Promise.resolve()
  private files?: Promise<void>
  private sends = new Map<string, { hash: string; operation: Promise<DeliveryReceipt> }>()
  private readonly source: string
  private nextLaunch = 0
  private readonly call: Caller
  constructor(
    private readonly io: GatewayIO,
    private readonly home = coordinatorHome(),
    call?: Caller,
  ) {
    this.blobs = new ArtifactStore(join(home, 'artifacts'))
    io.db.exec(tables)
    io.db.prepare("INSERT OR IGNORE INTO office_gateway_meta VALUES('source',?)").run(randomUUID())
    this.source = String(
      io.db.prepare("SELECT value FROM office_gateway_meta WHERE key='source'").get()!.value,
    )
    this.call = call ?? ((route, input) => localCall(home, 'host', 'gateway', route, input))
  }
  configure(bindings: Binding[]) {
    const fingerprint = digest(bindings)
    if (fingerprint === this.routingFingerprint) return
    this.atomic(() => {
      for (const row of this.io.db.prepare('SELECT id,data FROM office_route_cache').all()) {
        if (!bindings.some((b) => b.id === row.id)) {
          const old = JSON.parse(String(row.data))
          old.enabled = false
          this.io.db
            .prepare('UPDATE office_route_cache SET data=? WHERE id=?')
            .run(JSON.stringify(old), row.id)
        }
      }
      for (const item of bindings) {
        const b = bindingSchema.parse(item)
        this.io.db
          .prepare(
            'INSERT INTO office_route_cache VALUES(?,?,?) ON CONFLICT(id) DO UPDATE SET room=excluded.room,data=excluded.data',
          )
          .run(b.id, roomKey(b.address), JSON.stringify(b))
      }
    })
    this.routingFingerprint = fingerprint
  }
  private atomic<T>(fn: () => T): T {
    const db = this.io.db
    db.exec('SAVEPOINT managed_office')
    try {
      const result = fn()
      db.exec('RELEASE managed_office')
      return result
    } catch (e) {
      db.exec('ROLLBACK TO managed_office; RELEASE managed_office')
      throw e
    }
  }
  route(input: Incoming): Capture | undefined {
    const room = roomKey({
      tenant: gatewayTenant(input.account ?? input.connection, input.platform),
      connection: input.connection,
      chat: input.chat,
    })
    const refs = this.io.db.prepare(
      'SELECT a.binding,p.job FROM office_gateway_aliases a LEFT JOIN office_parent_refs p ON p.room=a.room AND p.platform=a.platform WHERE a.room=? AND a.platform=?',
    )
    const known = input.replyTo ? refs.get(room, input.replyTo) : null
    const thread = input.thread
      ? this.io.db
          .prepare(
            "SELECT a.binding,p.job FROM office_routed_messages a LEFT JOIN office_parent_refs p ON p.room=? AND p.platform=json_extract(a.data,'$.incoming.messageId') WHERE json_extract(a.data,'$.incoming.connection')=? AND json_extract(a.data,'$.incoming.chat')=? AND json_extract(a.data,'$.incoming.thread')=? AND (p.job IS NULL OR p.job IN (SELECT job FROM office_active_parents)) ORDER BY a.rowid DESC LIMIT 1",
          )
          .get(room, input.connection, input.chat, input.thread)
      : null
    const edited = input.editRevision ? refs.get(room, input.messageId) : undefined
    const candidate = edited ?? known ?? thread
    const previous =
      candidate &&
      (!candidate.job ||
        this.io.db.prepare('SELECT 1 FROM office_active_parents WHERE job=?').get(candidate.job))
        ? candidate
        : undefined
    const r =
      previous && !/^(?:新任务|另一件事|new task)/iu.test(input.text.trim())
        ? this.io.db.prepare('SELECT data FROM office_route_cache WHERE id=?').get(previous.binding)
        : this.io.db
            .prepare(
              "SELECT data FROM office_route_cache WHERE room=? AND json_extract(data,'$.enabled')=1",
            )
            .get(room)
    return r ? { binding: JSON.parse(String(r.data)), incoming: input } : undefined
  }
  /** Enclose the native Store.insertInbound AND routing stamp in a single gateway transaction. */
  capture<T extends { id: string }>(
    route: Capture,
    held: boolean,
    insert: () => T | undefined,
    ignored = false,
  ): T | undefined {
    return this.atomic(() => {
      const m = insert()
      if (!m) {
        if (!route.incoming.editRevision || ignored) return
        const old = this.io.db
          .prepare(
            'SELECT local_message FROM office_gateway_aliases WHERE room=? AND platform=? AND binding=?',
          )
          .get(roomKey(route.binding.address), route.incoming.messageId, route.binding.id)
        if (old) {
          const before = this.io.db
            .prepare('SELECT data FROM office_routed_messages WHERE message_id=?')
            .get(old.local_message)
          if (
            before &&
            (JSON.parse(String(before.data)) as Capture).incoming.sender === route.incoming.sender
          ) {
            const editKey = digest([
              roomKey(route.binding.address),
              route.incoming.messageId,
              route.incoming.editRevision,
            ])
            if (
              !this.io.db
                .prepare('SELECT 1 FROM office_gateway_events WHERE key=?')
                .get(digest([route.binding.id, editKey]))
            ) {
              this.io.db
                .prepare('UPDATE office_routed_messages SET data=?,admitted=0 WHERE message_id=?')
                .run(JSON.stringify({ ...route, capturedAt: Date.now() }), old.local_message)
              if (!held) this.admit(String(old.local_message))
            }
          }
        }
        return
      }
      this.io.db
        .prepare('INSERT INTO office_routed_messages VALUES(?,?,?,?)')
        .run(
          m.id,
          route.binding.id,
          JSON.stringify({ ...route, capturedAt: Date.now() }),
          ignored ? -1 : 0,
        )
      if (!held && !ignored) this.admit(m.id)
      return m
    })
  }
  private append(event: GatewayEvent) {
    const key = digest([event.bindingId, event.key])
    if (this.io.db.prepare('SELECT 1 FROM office_gateway_events WHERE key=?').get(key)) return
    this.io.db
      .prepare(
        'INSERT INTO office_gateway_events(seq,key,event) SELECT coalesce(max(seq),0)+1,?,? FROM office_gateway_events',
      )
      .run(key, JSON.stringify(event))
  }
  admit(messageId: string): boolean {
    return this.atomic(() => {
      const row = this.io.db
        .prepare('SELECT data,admitted FROM office_routed_messages WHERE message_id=?')
        .get(messageId)
      if (!row) return false
      if (row.admitted) return true
      const { binding, incoming: v, capturedAt } = JSON.parse(String(row.data)) as Capture
      const origin: Origin = {
        tenant: binding.address.tenant,
        connection: v.connection,
        chat: v.chat,
        thread: v.thread,
        messageId: v.messageId,
        sender: v.sender,
        replyTo: v.replyTo,
      }
      const materials = v.attachments.map((a) => ({
        kind: 'native',
        content: a.ref,
        name: portable(a.name),
      }))
      let body = v.text
      if (body.length > 32000) {
        materials.push({ kind: 'text', content: body, name: '原消息全文.md' })
        body =
          body.slice(0, 14000) + '\n完整消息已随附件暂存。以下为消息末尾。\n' + body.slice(-16000)
      }
      const event: MessageEvent = {
        kind: 'message',
        key: digest([roomKey(origin), v.messageId, v.editRevision ?? 'original']),
        bindingId: binding.id,
        origin,
        text: body,
        attachments: materials.map((a, i) => ({
          ref: digest([a.kind, i, a.content]),
          name: a.name,
        })),
        capturedAt,
        ...(v.editRevision ? { edited: true } : {}),
      }
      this.io.db
        .prepare('UPDATE office_routed_messages SET admitted=1 WHERE message_id=?')
        .run(messageId)
      if (binding.senders.length && !binding.senders.includes(v.sender)) return true
      if (!body.trim() && !materials.length) return true
      this.append(event)
      this.io.db
        .prepare('INSERT OR IGNORE INTO office_gateway_aliases VALUES(?,?,?,?,?)')
        .run(binding.id, roomKey(origin), v.messageId, v.localChat, messageId)
      for (const [i, a] of event.attachments.entries()) {
        const key = digest([event.key, a.ref])
        this.io.db
          .prepare('INSERT OR IGNORE INTO office_gateway_sources VALUES(?,?,?)')
          .run(key, materials[i].kind, materials[i].content)
        this.io.db
          .prepare('INSERT OR IGNORE INTO office_gateway_files VALUES(?,?,?,?,?,?,0,0)')
          .run(key, binding.id, event.key, a.ref, a.name, JSON.stringify(origin))
      }
      return true
    })
  }
  /** Both started and returned sends retain their delivery ID. An interrupted send can only be queried. */
  get(binding: string, id: string): DeliveryReceipt | null {
    const row = this.io.db
      .prepare('SELECT binding,receipt FROM office_gateway_sends WHERE id=?')
      .get(id)
    if (!row) return null
    if (row.binding !== binding) throw Error('delivery_scope_mismatch')
    const receipt = JSON.parse(String(row.receipt)) as DeliveryReceipt
    if (['started', 'unknown', 'not_applied'].includes(receipt.state) && !this.sends.has(id))
      return this.recover(id)
    return { ...receipt, effects: this.effectCounts(id) }
  }
  /** Repeated observations of a channel ID and intentional text chunks are counted independently. */
  private effectCounts(id: string) {
    const totals = { confirmed: 0, duplicates: 0, unattributed: 0 }
    const rows = this.io.db
      .prepare('SELECT idx,state FROM office_gateway_chunks WHERE id=?')
      .all(id)
    for (const row of rows) {
      let native: ReturnType<NonNullable<GatewayIO['evidence']>>
      try {
        native = this.io.evidence?.(digest([id, Number(row.idx)]))
      } catch {
        /* The accepted chunk still carries its persisted gateway receipt. */
      }
      const known = native?.confirmedCopies ?? 0
      const count = Math.max(
        known,
        row.state === 'confirmed' || native?.state === 'confirmed' ? 1 : 0,
      )
      totals.confirmed += count
      totals.duplicates += Math.max(0, known - 1)
      if (count > known) totals.unattributed++
    }
    return totals
  }
  private recover(id: string): DeliveryReceipt {
    return this.atomic(() => {
      const send = this.io.db
        .prepare('SELECT payload,receipt FROM office_gateway_sends WHERE id=?')
        .get(id)!
      const cmd = JSON.parse(String(send.payload)) as SendCommand
      const previous = JSON.parse(String(send.receipt)) as DeliveryReceipt
      const origin = this.io.db
        .prepare(
          'SELECT local_chat,local_message FROM office_gateway_aliases WHERE binding=? AND room=? AND platform=?',
        )
        .get(cmd.bindingId, roomKey(cmd.address), cmd.replyTo)
      let pending = false,
        unknown = false,
        applied = false,
        retryable = !(previous.state === 'not_applied' && !previous.retryable),
        last: string | undefined
      const rows = this.io.db
        .prepare('SELECT idx,state,receipt FROM office_gateway_chunks WHERE id=? ORDER BY idx')
        .all(id)
      for (const row of rows) {
        if (row.state === 'confirmed') {
          applied = true
          last = row.receipt ? String(row.receipt) : last
          continue
        }
        const proof = this.io.evidence?.(digest([id, Number(row.idx)]))
        if (proof?.state === 'confirmed') {
          applied = true
          last = proof.platformId ?? last
          this.confirmChunk(cmd, Number(row.idx), proof.platformId, origin)
        } else if (proof?.state === 'not_applied') {
          pending = true
          retryable &&= !!proof.retryable
          this.io.db
            .prepare("UPDATE office_gateway_chunks SET state='ready' WHERE id=? AND idx=?")
            .run(id, row.idx)
        } else if (row.state === 'ready' && !proof) pending = true
        else unknown = true
      }
      const state = unknown ? 'unknown' : pending || !applied ? 'not_applied' : 'confirmed'
      const result: DeliveryReceipt = {
        deliveryId: id,
        state,
        ...this.timing(id),
        effects: this.effectCounts(id),
        ...(state === 'confirmed' && last ? { platformId: last } : {}),
        ...(state === 'not_applied' ? { retryable: pending && retryable } : {}),
        ...(state === previous.state && previous.reason ? { reason: previous.reason } : {}),
      }
      this.io.db
        .prepare('UPDATE office_gateway_sends SET receipt=? WHERE id=?')
        .run(JSON.stringify(result), id)
      return result
    })
  }
  private confirmChunk(
    cmd: SendCommand,
    index: number,
    platformId: string | undefined,
    origin?: Readonly<Record<string, unknown>>,
  ) {
    this.io.db
      .prepare("UPDATE office_gateway_chunks SET state='confirmed',receipt=? WHERE id=? AND idx=?")
      .run(platformId ?? null, cmd.deliveryId, index)
    if (!platformId || !origin || cmd.targetBindingId) return
    const room = roomKey(cmd.address)
    this.io.db
      .prepare('INSERT OR IGNORE INTO office_gateway_aliases VALUES(?,?,?,?,?)')
      .run(cmd.bindingId, room, platformId, String(origin.local_chat), String(origin.local_message))
    this.io.db
      .prepare('INSERT OR REPLACE INTO office_parent_refs VALUES(?,?,?)')
      .run(room, platformId, cmd.parentTaskId)
  }
  private timing(id: string) {
    const row = this.io.db.prepare('SELECT elapsed FROM office_gateway_timings WHERE id=?').get(id)
    return row ? { transportMs: Number(row.elapsed) } : {}
  }
  async send(raw: SendCommand): Promise<DeliveryReceipt> {
    const cmd = sendSchema.parse(raw),
      key = cmd.deliveryId,
      hash = digest(cmd)
    const old = this.io.db.prepare('SELECT digest FROM office_gateway_sends WHERE id=?').get(key)
    if (old?.digest && old.digest !== hash) throw Error('delivery_request_conflict')
    const ongoing = this.sends.get(key)
    if (ongoing) {
      if (ongoing.hash !== hash) throw Error('delivery_request_conflict')
      return ongoing.operation
    }
    const done = this.get(cmd.bindingId, key)
    if (done && !(done.state === 'not_applied' && done.retryable)) return done
    const operation = this.execute(cmd, hash)
    this.sends.set(key, { hash, operation })
    try {
      return await operation
    } finally {
      this.sends.delete(key)
    }
  }
  private async execute(cmd: SendCommand, hash: string): Promise<DeliveryReceipt> {
    const { deliveryId: id, part } = cmd
    const row = this.io.db
      .prepare('SELECT data FROM office_route_cache WHERE id=?')
      .get(cmd.bindingId)
    if (!row) throw Error('binding_missing')
    const sourceBinding = bindingSchema.parse(JSON.parse(String(row.data)))
    const origin = this.io.db
      .prepare('SELECT * FROM office_gateway_aliases WHERE binding=? AND room=? AND platform=?')
      .get(cmd.bindingId, roomKey(sourceBinding.address), cmd.replyTo)
    if (!origin) throw Error('reply_target_unavailable')
    const b = this.io.db
      .prepare('SELECT data FROM office_routed_messages WHERE message_id=?')
      .get(origin.local_message)
    if (!b) throw Error('original_message_unavailable')
    const capture: Capture = JSON.parse(String(b.data))
    let target: { agent: string; chat: string; reply?: string } = {
      chat: String(origin.local_chat),
      agent: capture.incoming.agent,
      reply: String(origin.local_message),
    }
    if (cmd.targetBindingId) {
      const row = this.io.db
        .prepare('SELECT data FROM office_route_cache WHERE id=?')
        .get(cmd.targetBindingId)
      const b = row && bindingSchema.parse(JSON.parse(String(row.data)))
      const bound = b && this.io.destination?.(b)
      if (
        !b?.enabled ||
        b.projectId !== sourceBinding.projectId ||
        !bound ||
        roomKey(b.address) !== roomKey(cmd.address) ||
        cmd.address.thread
      )
        return {
          deliveryId: id,
          state: 'not_applied',
          reason: 'recipient_changed',
          retryable: false,
        }
      target = bound
    } else if (
      roomKey(cmd.address) !== roomKey(sourceBinding.address) ||
      (capture.incoming.thread ?? '') !== (cmd.address.thread ?? '')
    )
      throw Error('thread_scope_mismatch')
    const auth = () => this.call<{ allowed: boolean; reason?: string }>('delivery/authorized', cmd)
    const save = (receipt: DeliveryReceipt) => {
      Object.assign(receipt, this.timing(id), { effects: this.effectCounts(id) })
      this.io.db
        .prepare('UPDATE office_gateway_sends SET receipt=? WHERE id=?')
        .run(JSON.stringify(receipt), id)
      return receipt
    }
    const initial = await auth()
    if (!initial.allowed)
      return {
        deliveryId: id,
        state: 'not_applied',
        reason: initial.reason ?? 'expired_delivery',
        retryable: false,
      }
    let file: string | undefined
    if (part.kind === 'file') file = await this.blobs.verifiedPath(cmd.bindingId, part.artifact)
    const limit = Math.max(1, this.io.textLimit(cmd.address.connection))
    const chunks: string[] = []
    if (part.kind === 'file') chunks.push('')
    else {
      let current = ''
      for (const char of part.text) {
        if (current.length + char.length > limit && current) {
          chunks.push(current)
          current = ''
        }
        current += char
      }
      if (current) chunks.push(current)
    }
    const firstIntent = this.atomic(() => {
      const admission = this.io.db
        .prepare('INSERT OR IGNORE INTO office_gateway_sends VALUES(?,?,?,?,?)')
        .run(
          id,
          cmd.bindingId,
          JSON.stringify(cmd),
          hash,
          JSON.stringify({ deliveryId: id, state: 'started' }),
        )
      if (!admission.changes) return false
      for (const [i, text] of chunks.entries())
        this.io.db
          .prepare("INSERT OR IGNORE INTO office_gateway_chunks VALUES(?,?,?,'ready',NULL)")
          .run(id, i, text)
      return true
    })
    let last: string | undefined
    for (const chunk of this.io.db
      .prepare('SELECT * FROM office_gateway_chunks WHERE id=? ORDER BY idx')
      .all(id)) {
      if (chunk.state === 'confirmed') {
        last = String(chunk.receipt ?? '')
        continue
      }
      const current = await auth()
      const chunkId = digest([id, Number(chunk.idx)]),
        proof = firstIntent ? undefined : this.io.evidence?.(chunkId)
      if (proof?.state === 'confirmed') {
        this.atomic(() => this.confirmChunk(cmd, Number(chunk.idx), proof.platformId, origin))
        last = proof.platformId
        continue
      }
      if (
        proof?.state === 'unknown' ||
        proof?.state === 'started' ||
        ((chunk.state === 'started' || chunk.state === 'unknown') && proof?.state !== 'not_applied')
      )
        return save({
          deliveryId: id,
          state: 'unknown',
          reason: '渠道调用已开始，尚无可验证的回执。',
        })
      if (proof?.state === 'not_applied' && !proof.retryable)
        return save({
          deliveryId: id,
          state: 'not_applied',
          retryable: false,
          reason: '渠道未接受该分件。',
        })
      if (!current.allowed)
        return save({
          deliveryId: id,
          state: 'not_applied',
          reason: current.reason ?? 'expired_delivery',
          retryable: false,
        })
      this.io.db
        .prepare("UPDATE office_gateway_chunks SET state='started' WHERE id=? AND idx=?")
        .run(id, chunk.idx)
      let receipt: DeliveryReceipt
      const started = performance.now()
      try {
        const result = await this.io.send({
          ...target,
          part: {
            text: String(chunk.payload),
            file,
            name: part.kind === 'file' ? part.artifact.name : undefined,
            notice: part.kind === 'text' && part.notice,
          },
          deliveryId: chunkId,
        })
        if (result.state === 'uncertain')
          receipt = { deliveryId: id, state: 'unknown', reason: '投递结果未知。' }
        else if (file && result.degraded?.includes('files_dropped'))
          receipt = {
            deliveryId: id,
            state: 'not_applied',
            reason: '渠道未接受该附件。',
            retryable: false,
          }
        else receipt = { deliveryId: id, state: 'confirmed', platformId: result.platformId }
      } catch (err) {
        const e = err as { code?: string; message?: string }
        const refused = [
          'not_connected',
          'send_forbidden',
          'send_too_large',
          'send_chat_gone',
          'send_rate_limited',
          'agent_paused',
        ].includes(e.code ?? '')
        const reason =
          e.code === 'send_too_large'
            ? '附件超过渠道允许的大小。'
            : e.code === 'send_forbidden'
              ? '渠道拒绝了向该收件方发送。'
              : e.code === 'send_chat_gone'
                ? '收件会话已失效。'
                : refused
                  ? '渠道暂未接受投递。'
                  : '渠道调用已开始，尚无可验证的回执。'
        receipt = {
          deliveryId: id,
          state: refused ? 'not_applied' : 'unknown',
          reason,
          retryable: ['not_connected', 'send_rate_limited'].includes(e.code ?? ''),
        }
      }
      this.atomic(() => {
        this.io.db
          .prepare(
            'INSERT INTO office_gateway_timings VALUES(?,?) ON CONFLICT(id) DO UPDATE SET elapsed=elapsed+excluded.elapsed',
          )
          .run(id, Math.max(0, Math.round(performance.now() - started)))
        if (receipt.state === 'confirmed')
          this.confirmChunk(cmd, Number(chunk.idx), receipt.platformId, origin)
        else {
          this.io.db
            .prepare('UPDATE office_gateway_chunks SET state=?,receipt=? WHERE id=? AND idx=?')
            .run(receipt.state === 'not_applied' ? 'ready' : receipt.state, null, id, chunk.idx)
          save(receipt)
        }
      })
      if (receipt.state !== 'confirmed') return receipt
      last = receipt.platformId
    }
    return save({ deliveryId: id, state: 'confirmed', platformId: last })
  }
  private refreshBindings() {
    const next = this.bindingReads
      .catch(() => {})
      .then(async () => this.configure(await this.call<Binding[]>('bindings', {})))
    this.bindingReads = next
    return next
  }
  async syncOnce() {
    await this.refreshBindings()
    const remote = await this.call<{ cursor: number }>('cursor', { source: this.source })
    const local = Number(
      this.io.db.prepare("SELECT value FROM office_gateway_meta WHERE key='acked'").get()?.value ??
        0,
    )
    const cursor = Math.min(local, remote.cursor)
    for (const r of this.io.db
      .prepare('SELECT seq,event FROM office_gateway_events WHERE seq>? ORDER BY seq LIMIT 100')
      .all(cursor)) {
      const event = JSON.parse(String(r.event)) as GatewayEvent
      const result = await this.call<{ cursor: number; jobId?: string }>('ingest', {
        source: this.source,
        seq: Number(r.seq),
        event,
      })
      if (result.cursor < Number(r.seq)) throw Error('invalid_gateway_ack')
      this.atomic(() => {
        if (result.jobId && event.kind === 'message')
          this.io.db
            .prepare('INSERT OR REPLACE INTO office_parent_refs VALUES(?,?,?)')
            .run(roomKey(event.origin), event.origin.messageId, result.jobId)
        this.io.db
          .prepare("INSERT OR REPLACE INTO office_gateway_meta VALUES('acked',?)")
          .run(String(r.seq))
      })
    }
    const prior = this.io.db
      .prepare("SELECT value FROM office_gateway_meta WHERE key='routing_version'")
      .get()
    const snapshot = await this.call<{ version: number; active?: string[] }>(
      'routes',
      prior ? { version: Number(prior.value) } : {},
    )
    if (snapshot.active)
      this.atomic(() => {
        this.io.db.exec('DELETE FROM office_active_parents')
        const insert = this.io.db.prepare('INSERT INTO office_active_parents VALUES(?)')
        for (const job of snapshot.active!) insert.run(job)
        this.io.db
          .prepare("INSERT OR REPLACE INTO office_gateway_meta VALUES('routing_version',?)")
          .run(String(snapshot.version))
      })
  }
  async stageOnce() {
    const rows = this.io.db
      .prepare('SELECT * FROM office_gateway_files WHERE done=0 AND due<=? ORDER BY rowid LIMIT 4')
      .all(Date.now())
    await Promise.all(
      rows.map(async (row) => {
        const origin: Origin = JSON.parse(String(row.origin))
        const tmp = join(this.home, 'gateway-temp', digest(String(row.binding)), digest(row.key))
        await mkdir(tmp, { recursive: true, mode: 0o700 })
        const path = join(tmp, 'downloaded'),
          partial = join(tmp, 'partial')
        let committed = false
        try {
          let result: Extract<GatewayEvent, { kind: 'attachment' }>['result']
          try {
            if (
              !(await stat(path).catch((e) => {
                if (e.code === 'ENOENT') return null
                throw e
              }))
            ) {
              const source = this.io.db
                .prepare('SELECT kind,content FROM office_gateway_sources WHERE key=?')
                .get(row.key)
              if (source?.kind === 'text')
                await writeFile(partial, String(source.content), { mode: 0o600 })
              else
                await this.io.download(
                  origin.connection,
                  String(source?.content ?? row.ref),
                  String(row.name),
                  partial,
                )
              await rename(partial, path)
            }
            result = {
              state: 'ready',
              artifact: await this.blobs.freeze(
                String(row.binding),
                path,
                undefined,
                String(row.name),
              ),
            }
          } catch (err) {
            const reason = err instanceof Error ? err.message : 'attachment_failure'
            if (
              !/no longer available|unsupported|expired|forbidden|not found|cannot download/i.test(
                reason,
              )
            ) {
              this.io.db
                .prepare('UPDATE office_gateway_files SET due=? WHERE key=?')
                .run(Date.now() + 3000, row.key)
              return
            }
            result = { state: 'unavailable', reason }
          }
          this.atomic(() => {
            this.append({
              kind: 'attachment',
              bindingId: String(row.binding),
              key: digest([row.key, 'attachment', result]),
              origin,
              sourceEventKey: String(row.source),
              ref: String(row.ref),
              result,
            })
            this.io.db.prepare('UPDATE office_gateway_files SET done=1 WHERE key=?').run(row.key)
          })
          committed = true
        } finally {
          if (committed) await rm(tmp, { recursive: true, force: true })
        }
      }),
    )
  }
  async start() {
    this.stopServer = await localServer(
      this.home,
      'gateway',
      ['gateway'],
      async (_r, route, input, includeEffects) => {
        if (route === 'health') return { running: true, pid: process.pid }
        if (route === 'catalog') return this.io.catalog()
        if (route === 'bindings/refresh') {
          await this.refreshBindings()
          return { ready: true }
        }
        if (route === 'draft') {
          const q = z
            .object({ bindingId: id, parentTaskId: id, origin: originSchema, brief: text })
            .strict()
            .parse(input)
          const row = this.io.db
            .prepare(
              'SELECT m.data FROM office_gateway_aliases a JOIN office_routed_messages m ON a.local_message=m.message_id WHERE a.binding=? AND a.room=? AND a.platform=? AND m.admitted=1',
            )
            .get(q.bindingId, roomKey(q.origin), q.origin.messageId)
          if (!row) throw Error('source_scope_mismatch')
          const v = (JSON.parse(String(row.data)) as Capture).incoming
          if (v.sender !== q.origin.sender || v.thread !== q.origin.thread)
            throw Error('source_scope_mismatch')
          return draftReply(
            this.home,
            q.bindingId,
            q.parentTaskId,
            q.brief,
            {
              messages: this.io.history?.(v.localChat) ?? [{ text: v.text }],
              contact: this.io.contact?.(v),
            },
            AbortSignal.timeout(120000),
          )
        }
        if (route === 'delivery/send')
          return receiptForClient(await this.send(sendSchema.parse(input)), includeEffects)
        if (route === 'delivery/get') {
          const q = input as { bindingId: string; deliveryId: string }
          return receiptForClient(this.get(q.bindingId, q.deliveryId), includeEffects)
        }
        throw Error('unknown_gateway_request')
      },
    )
    // A receipt is only confirmed when every chunk was acknowledged before the old process ended.
    this.atomic(() => {
      for (const row of this.io.db
        .prepare(
          "SELECT id FROM office_gateway_sends WHERE json_extract(receipt,'$.state')='started'",
        )
        .all()) {
        this.recover(String(row.id))
      }
    })
    this.closing = false
    // Admission can have been committed by Mingle just before a crash.
    for (const row of this.io.db
      .prepare(
        "SELECT o.message_id FROM office_routed_messages o JOIN messages m ON m.id=o.message_id WHERE o.admitted=0 AND m.state='received'",
      )
      .all())
      this.admit(String(row.message_id))
    await this.syncOnce().catch(() => this.ensureHost())
    const tick = () => {
      if (this.closing) return
      this.files ??= this.stageOnce()
        .catch(() => {})
        .finally(() => {
          this.files = undefined
        })
      this.sync ??= this.syncOnce()
        .catch(() => this.ensureHost())
        .finally(() => {
          this.sync = undefined
        })
    }
    this.timer = setInterval(tick, 400)
    this.timer.unref()
    tick()
  }
  private async ensureHost() {
    if (
      Date.now() < this.nextLaunch ||
      !this.io.db
        .prepare(
          "SELECT 1 FROM office_route_cache WHERE json_extract(data,'$.enabled')=1 UNION ALL SELECT 1 FROM office_active_parents UNION ALL SELECT 1 FROM office_gateway_events WHERE seq>coalesce((SELECT cast(value AS INTEGER) FROM office_gateway_meta WHERE key='acked'),0) LIMIT 1",
        )
        .get()
    )
      return
    this.nextLaunch = Date.now() + 10000
    try {
      const info = JSON.parse(await readFile(join(this.home, 'installation.json'), 'utf8'))
      if (typeof info.entry !== 'string') return
      const child = spawn(process.execPath, [info.entry], {
        env: { ...process.env, BIGDOG_COORDINATOR_HOME: this.home },
        detached: true,
        windowsHide: true,
        stdio: 'ignore',
      })
      child.on('error', () => {})
      child.unref()
    } catch {
      /* Desktop discovery may not yet exist. Staged messages remain durable. */
    }
  }
  async close() {
    this.closing = true
    clearInterval(this.timer)
    await this.stopServer?.()
    await Promise.allSettled([
      this.files,
      this.sync,
      ...[...this.sends.values()].map((s) => s.operation),
    ])
  }
}

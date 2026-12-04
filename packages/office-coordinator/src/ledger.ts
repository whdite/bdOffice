import { DatabaseSync } from 'node:sqlite'
import { randomUUID } from 'node:crypto'
import { pilotReport } from './pilot'
import {
  bindingSchema,
  deliveryReceiptSchema,
  digest,
  roomKey,
  type Binding,
  type Origin,
  type Artifact,
  type OfficePlan,
  type OfficeReceipt,
  type SendCommand,
  type DeliveryReceipt,
} from './protocol'

export interface Material {
  key: string
  source: string
  name: string
  artifact?: Artifact
  error?: string
}
export interface Child {
  requestId: string
  revision: number
  plan: OfficePlan
  receipt?: OfficeReceipt
  stopped?: boolean
  latestInput?: Artifact
  repairOf?: string
  recoveredAdmission?: boolean
}
export interface Part {
  command: SendCommand
  receipt?: DeliveryReceipt
  decision?: string
  question?: Question
  reviewed?: boolean
  supersededBy?: string
  terminalNotice?: boolean
  recovered?: boolean
}
export interface Question {
  allowRound?: boolean
  id: string
  kind: 'clarification' | 'approval' | 'conflict' | 'routing' | 'delivery' | 'recipient'
  text: string
  child?: string
  officeRevision?: number
  choices?: string[]
  deliveryId?: string
}
export interface Job {
  id: string
  bindingId: string
  origin: Origin
  revision: number
  version: number
  stage: 'materials' | 'planning' | 'office' | 'returning' | 'completed' | 'cancelled' | 'failed'
  messages: Array<{ key: string; text: string }>
  materials: Material[]
  children: Child[]
  parts: Part[]
  question?: Question
  recipientRequest?: Question
  plan?: OfficePlan
  communicationBrief?: string
  destination?: Binding['address'] & { bindingId: string; approvedByOwner?: boolean }
  officeRevision?: number
  controlPending?: string
  reason?: string
  createdAt: number
  updatedAt: number
}
export type Kind = 'plan' | 'communicate' | 'office' | 'control' | 'send'
export interface Command {
  id: string
  jobId: string
  rev: number
  kind: Kind
  target: string
  owner: string
  epoch: number
  tries: number
}
type Row = Record<string, unknown>
export type DecisionAction =
  'answer' | 'allow' | 'deny' | 'pause' | 'resume' | 'cancel' | 'retry' | 'reconcile'
const schema = `
CREATE TABLE IF NOT EXISTS bindings(id TEXT PRIMARY KEY, room TEXT NOT NULL, data TEXT NOT NULL);
CREATE UNIQUE INDEX IF NOT EXISTS enabled_room ON bindings(room) WHERE json_extract(data,'$.enabled')=1;
CREATE TABLE IF NOT EXISTS jobs(id TEXT PRIMARY KEY, scope TEXT NOT NULL REFERENCES bindings(id), data TEXT NOT NULL, updated INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS jobs_scope ON jobs(scope,updated);
CREATE INDEX IF NOT EXISTS jobs_panel_active ON jobs(id) WHERE json_extract(data,'$.stage') NOT IN ('completed','failed','cancelled');
CREATE TABLE IF NOT EXISTS aliases(scope TEXT NOT NULL, key TEXT NOT NULL, job TEXT NOT NULL REFERENCES jobs(id), decision TEXT, PRIMARY KEY(scope,key));
CREATE TABLE IF NOT EXISTS inbox(key TEXT PRIMARY KEY, digest TEXT NOT NULL, job TEXT REFERENCES jobs(id), event TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS inbox_messages_by_job ON inbox(job) WHERE json_extract(event,'$.kind')='message';
CREATE TABLE IF NOT EXISTS panel_unread(seq INTEGER PRIMARY KEY AUTOINCREMENT, message TEXT NOT NULL UNIQUE REFERENCES inbox(key));
CREATE TRIGGER IF NOT EXISTS panel_new_message AFTER INSERT ON inbox
WHEN NEW.job IS NOT NULL AND json_extract(NEW.event,'$.kind')='message'
BEGIN INSERT INTO panel_unread(message) VALUES(NEW.key); END;
CREATE TABLE IF NOT EXISTS cursors(source TEXT PRIMARY KEY, seq INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS offsets(source TEXT NOT NULL,seq INTEGER NOT NULL,key TEXT NOT NULL,PRIMARY KEY(source,seq));
CREATE TABLE IF NOT EXISTS commands(id TEXT PRIMARY KEY, job TEXT NOT NULL REFERENCES jobs(id), rev INTEGER NOT NULL, kind TEXT NOT NULL, target TEXT NOT NULL, status TEXT NOT NULL, due INTEGER NOT NULL, owner TEXT, epoch INTEGER NOT NULL DEFAULT 0, lease INTEGER NOT NULL DEFAULT 0, tries INTEGER NOT NULL DEFAULT 0);
CREATE INDEX IF NOT EXISTS commands_due ON commands(status,due);
CREATE TABLE IF NOT EXISTS decisions(id TEXT PRIMARY KEY, digest TEXT NOT NULL, job TEXT NOT NULL REFERENCES jobs(id), payload TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS events(seq INTEGER PRIMARY KEY AUTOINCREMENT, job TEXT NOT NULL REFERENCES jobs(id), version INTEGER NOT NULL, kind TEXT NOT NULL, detail TEXT NOT NULL, at INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS events_job ON events(job,seq);
CREATE TABLE IF NOT EXISTS late_receipts(command TEXT NOT NULL,epoch INTEGER NOT NULL,receipt TEXT NOT NULL,PRIMARY KEY(command,epoch));
CREATE TABLE IF NOT EXISTS memory(scope TEXT NOT NULL, kind TEXT NOT NULL, source TEXT NOT NULL, subject TEXT NOT NULL, value TEXT NOT NULL, at INTEGER NOT NULL, PRIMARY KEY(scope,kind,source));
CREATE TABLE IF NOT EXISTS memory_exclusions(scope TEXT NOT NULL,kind TEXT NOT NULL,source TEXT NOT NULL,PRIMARY KEY(scope,kind,source));
CREATE TABLE IF NOT EXISTS measurements(id INTEGER PRIMARY KEY,scope TEXT NOT NULL,job TEXT,kind TEXT NOT NULL,value INTEGER NOT NULL,at INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS measurements_scope ON measurements(scope,kind,id);
`

export class CoordinatorLedger {
  readonly db: DatabaseSync
  private inTransaction = false
  constructor(
    file: string,
    readonly now: () => number = Date.now,
  ) {
    this.db = new DatabaseSync(file)
    this.db.exec(
      'PRAGMA busy_timeout=5000; PRAGMA journal_mode=WAL; PRAGMA foreign_keys=ON; PRAGMA synchronous=FULL;',
    )
    const version = Number(this.db.prepare('PRAGMA user_version').get()!.user_version)
    if (version > 1) {
      this.db.close()
      throw new Error('coordinator_schema_newer')
    }
    this.tx(() => {
      this.db.exec(schema)
      this.db.exec('PRAGMA user_version=1')
    })
  }
  close() {
    this.db.close()
  }
  tx<T>(fn: () => T): T {
    if (this.inTransaction) return fn()
    this.db.exec('BEGIN IMMEDIATE')
    this.inTransaction = true
    try {
      const result = fn()
      this.db.exec('COMMIT')
      return result
    } catch (e) {
      this.db.exec('ROLLBACK')
      throw e
    } finally {
      this.inTransaction = false
    }
  }
  bind(input: Binding): Binding {
    const binding = bindingSchema.parse(input)
    return this.tx(() => {
      const old = this.binding(binding.id)
      if (
        old &&
        digest([old.projectId, roomKey(old.address)]) !==
          digest([binding.projectId, roomKey(binding.address)])
      )
        throw new Error('binding_identity_conflict')
      this.db
        .prepare(
          'INSERT INTO bindings VALUES(?,?,?) ON CONFLICT(id) DO UPDATE SET data=excluded.data',
        )
        .run(binding.id, roomKey(binding.address), JSON.stringify(binding))
      return binding
    })
  }
  binding(id: string): Binding | undefined {
    return this.parsed<Binding>('SELECT data FROM bindings WHERE id=?', id)
  }
  bindings(): Binding[] {
    return this.db
      .prepare('SELECT data FROM bindings ORDER BY rowid')
      .all()
      .map((r) => JSON.parse(String(r.data)))
  }
  get(id: string): Job {
    const job = this.parsed<Job>('SELECT data FROM jobs WHERE id=?', id)
    if (!job) throw new Error('parent_task_not_found')
    return job
  }
  private parsed<T>(sql: string, key: string): T | undefined {
    const r = this.db.prepare(sql).get(key)
    return r ? (JSON.parse(String(r.data)) as T) : undefined
  }
  list(scope?: string, limit = 100): Job[] {
    const rows = scope
      ? this.db
          .prepare('SELECT data FROM jobs WHERE scope=? ORDER BY updated DESC,rowid DESC LIMIT ?')
          .all(scope, limit)
      : this.db.prepare('SELECT data FROM jobs ORDER BY updated DESC,rowid DESC LIMIT ?').all(limit)
    return rows.map((r) => JSON.parse(String(r.data)))
  }
  active(scope: string, origin: Origin): Job[] {
    return this.db
      .prepare(
        "SELECT data FROM jobs WHERE scope=? AND json_extract(data,'$.origin.sender')=? AND coalesce(json_extract(data,'$.origin.thread'),'')=? AND json_extract(data,'$.stage') NOT IN ('completed','cancelled','failed') ORDER BY updated DESC",
      )
      .all(scope, origin.sender, origin.thread ?? '')
      .map((r) => JSON.parse(String(r.data)))
  }
  withDecisions(scope: string, origin: Origin): Job[] {
    const rows = this.db
      .prepare(
        `SELECT data FROM jobs WHERE scope=? AND json_extract(data,'$.origin.sender')=? AND coalesce(json_extract(data,'$.origin.thread'),'')=?
      AND (json_extract(data,'$.question') IS NOT NULL OR json_extract(data,'$.recipientRequest') IS NOT NULL
        OR EXISTS(SELECT 1 FROM json_each(data,'$.parts') p WHERE json_extract(p.value,'$.question') IS NOT NULL))`,
      )
      .all(scope, origin.sender, origin.thread ?? '')
    return rows.map((r) => JSON.parse(String(r.data)))
  }
  /** Caller holds the transaction that also records its next command or input cursor. */
  save(job: Job, kind: string, detail = '') {
    job.version++
    job.updatedAt = this.now()
    this.db
      .prepare(
        'INSERT INTO jobs VALUES(?,?,?,?) ON CONFLICT(id) DO UPDATE SET data=excluded.data,updated=excluded.updated',
      )
      .run(job.id, job.bindingId, JSON.stringify(job), job.updatedAt)
    this.db
      .prepare('INSERT INTO events(job,version,kind,detail,at) VALUES(?,?,?,?,?)')
      .run(job.id, job.version, kind, detail.slice(0, 1024), job.updatedAt)
  }
  create(scope: string, origin: Origin): Job {
    return {
      id: randomUUID(),
      bindingId: scope,
      origin,
      revision: 1,
      version: 0,
      stage: 'materials',
      messages: [],
      materials: [],
      children: [],
      parts: [],
      createdAt: this.now(),
      updatedAt: this.now(),
    }
  }
  alias(scope: string, key: string, job: string, decision?: string) {
    this.db
      .prepare('INSERT INTO aliases VALUES(?,?,?,?) ON CONFLICT(scope,key) DO NOTHING')
      .run(scope, key, job, decision ?? null)
  }
  lookup(scope: string, key: string): { job: string; decision?: string } | undefined {
    const r = this.db
      .prepare('SELECT job,decision FROM aliases WHERE scope=? AND key=?')
      .get(scope, key)
    return r
      ? { job: String(r.job), ...(r.decision ? { decision: String(r.decision) } : {}) }
      : undefined
  }
  cursor(source: string): number {
    return Number(this.db.prepare('SELECT seq FROM cursors WHERE source=?').get(source)?.seq ?? 0)
  }
  advance(source: string, seq: number) {
    this.db
      .prepare(
        'INSERT INTO cursors VALUES(?,?) ON CONFLICT(source) DO UPDATE SET seq=max(seq,excluded.seq)',
      )
      .run(source, seq)
  }
  enqueue(job: Job, kind: Kind, target: string, due = this.now(), rev = job.revision) {
    const id = digest([job.id, rev, kind, target])
    this.db
      .prepare(
        "INSERT INTO commands(id,job,rev,kind,target,status,due) VALUES(?,?,?,?,?,'ready',?) ON CONFLICT(id) DO NOTHING",
      )
      .run(id, job.id, rev, kind, target, due)
  }
  claim(
    owner: string,
    leaseMs: number,
    kinds: readonly Kind[] = ['plan', 'communicate', 'office', 'control', 'send'],
  ): Command | undefined {
    if (!kinds.length) return
    return this.tx(() => {
      const now = this.now()
      // Different parts/control commands can progress while a model or child task waits.
      const row = this.db
        .prepare(
          'SELECT * FROM commands WHERE kind IN (' +
            kinds.map(() => '?').join(',') +
            ") AND ((status='ready' AND due<=?) OR (status='busy' AND lease<=?)) ORDER BY due,rowid LIMIT 1",
        )
        .get(...kinds, now, now)
      if (!row) return
      const epoch = Number(row.epoch) + 1
      this.db
        .prepare(
          "UPDATE commands SET status='busy',owner=?,epoch=?,lease=?,tries=tries+1 WHERE id=?",
        )
        .run(owner, epoch, now + leaseMs, row.id)
      return {
        id: String(row.id),
        jobId: String(row.job),
        rev: Number(row.rev),
        kind: row.kind as Kind,
        target: String(row.target),
        owner,
        epoch,
        tries: Number(row.tries) + 1,
      }
    })
  }
  held(c: Command): boolean {
    return !!this.db
      .prepare(
        "SELECT 1 FROM commands WHERE id=? AND status='busy' AND owner=? AND epoch=? AND lease>?",
      )
      .get(c.id, c.owner, c.epoch, this.now())
  }
  renew(c: Command, leaseMs: number): boolean {
    return (
      this.db
        .prepare(
          "UPDATE commands SET lease=? WHERE id=? AND status='busy' AND owner=? AND epoch=? AND lease>?",
        )
        .run(this.now() + leaseMs, c.id, c.owner, c.epoch, this.now()).changes === 1
    )
  }
  settle(c: Command, update: (j: Job) => number | undefined | void): boolean {
    return this.tx(() => {
      if (!this.held(c)) return false
      const delay = update(this.get(c.jobId))
      this.db
        .prepare('UPDATE commands SET status=?,due=?,lease=0,owner=NULL WHERE id=?')
        .run(delay === undefined ? 'done' : 'ready', this.now() + (delay ?? 0), c.id)
      return true
    })
  }
  late(c: Command, receipt: unknown) {
    this.tx(() => {
      const stored = this.db
        .prepare('INSERT OR IGNORE INTO late_receipts VALUES(?,?,?)')
        .run(c.id, c.epoch, JSON.stringify(receipt))
      if (!stored.changes || c.kind !== 'send') return
      const parsed = deliveryReceiptSchema.safeParse(receipt)
      if (
        !parsed.success ||
        parsed.data.deliveryId !== c.target ||
        parsed.data.state !== 'confirmed'
      )
        return
      const part = this.get(c.jobId).parts.find((p) => p.command.deliveryId === c.target)
      if (part && !part.reviewed && !part.supersededBy && part.receipt?.state !== 'confirmed') {
        this.db
          .prepare(
            "UPDATE commands SET status='ready',due=? WHERE id=? AND status IN ('ready','done')",
          )
          .run(this.now(), c.id)
      }
    })
  }
  lateConfirmation(c: Command): DeliveryReceipt | undefined {
    const row = this.db
      .prepare(
        "SELECT receipt FROM late_receipts WHERE command=? AND json_extract(receipt,'$.deliveryId')=? AND json_extract(receipt,'$.state')='confirmed' ORDER BY epoch DESC LIMIT 1",
      )
      .get(c.id, c.target)
    if (!row) return
    const result = deliveryReceiptSchema.safeParse(JSON.parse(String(row.receipt)))
    return result.success ? result.data : undefined
  }
  recordDecision(requestId: string, payload: unknown, job: Job): boolean {
    const hash = digest(payload),
      r = this.db.prepare('SELECT digest,job FROM decisions WHERE id=?').get(requestId)
    if (r) {
      if (r.digest !== hash || r.job !== job.id) throw new Error('request_conflict')
      return false
    }
    this.db
      .prepare('INSERT INTO decisions VALUES(?,?,?,?)')
      .run(requestId, hash, job.id, JSON.stringify(payload))
    return true
  }
  decision<T>(id: string): T {
    const r = this.db.prepare('SELECT payload FROM decisions WHERE id=?').get(id)
    if (!r) throw Error('decision_not_found')
    return JSON.parse(String(r.payload))
  }
  events(
    jobId: string,
    after = 0,
  ): Array<{ seq: number; version: number; kind: string; detail: string; at: number }> {
    return this.db
      .prepare(
        'SELECT seq,version,kind,detail,at FROM events WHERE job=? AND seq>? ORDER BY seq LIMIT 200',
      )
      .all(jobId, after) as unknown as ReturnType<CoordinatorLedger['events']>
  }
  private memoryScope(binding: string, kind: string) {
    const owner = this.binding(binding)
    if (!owner) throw Error('binding_missing')
    return kind === 'project' ? 'project:' + owner.projectId : 'room:' + binding
  }
  remember(
    binding: string,
    kind: 'preference' | 'project' | 'evidence',
    source: string,
    subject: string,
    value: string,
  ) {
    const scope = this.memoryScope(binding, kind)
    if (
      kind === 'evidence' &&
      this.db
        .prepare('SELECT 1 FROM memory_exclusions WHERE scope=? AND kind=? AND source=?')
        .get(scope, kind, source)
    )
      return
    this.db
      .prepare(
        'INSERT INTO memory VALUES(?,?,?,?,?,?) ON CONFLICT(scope,kind,source) DO UPDATE SET subject=excluded.subject,value=excluded.value,at=excluded.at',
      )
      .run(scope, kind, source, subject, value.slice(0, 2000), this.now())
  }
  forget(binding: string, kind: string, source: string) {
    const scope = this.memoryScope(binding, kind)
    this.tx(() => {
      if (kind === 'evidence')
        this.db
          .prepare('INSERT OR IGNORE INTO memory_exclusions VALUES(?,?,?)')
          .run(scope, kind, source)
      this.db
        .prepare('DELETE FROM memory WHERE scope=? AND kind=? AND source=?')
        .run(scope, kind, source)
    })
  }
  memories(binding: string) {
    return this.db
      .prepare(
        'SELECT kind,source,subject,value,at FROM memory WHERE scope IN (?,?) ORDER BY at DESC LIMIT 200',
      )
      .all(this.memoryScope(binding, 'project'), this.memoryScope(binding, 'preference'))
  }
  recall(scope: string, actor: string, query: string): string[] {
    // Filter by authority in SQL before ranking any content.
    const rows = this.db
      .prepare(
        "SELECT kind,value,at FROM memory WHERE scope IN (?,?) AND (kind<>'preference' OR subject=?) ORDER BY at DESC LIMIT 100",
      )
      .all(this.memoryScope(scope, 'project'), this.memoryScope(scope, 'preference'), actor)
    const terms = query.toLowerCase().match(/[\p{Script=Han}]{2}|[a-z0-9_-]{3,}/gu) ?? []
    const score = (r: Row) => terms.filter((t) => String(r.value).toLowerCase().includes(t)).length
    return rows
      .sort((a, b) => score(b) - score(a) || Number(b.at) - Number(a.at))
      .slice(0, 6)
      .map((r) => String(r.kind) + ': ' + String(r.value).slice(0, 700))
  }
  measure(scope: string, job: string | undefined, kind: string, value: number) {
    this.db
      .prepare('INSERT INTO measurements(scope,job,kind,value,at) VALUES(?,?,?,?,?)')
      .run(scope, job ?? null, kind, Math.max(0, Math.round(value)), this.now())
  }
  /** Current resource states and immutable effect evidence, separately from latency samples. */
  pilot(binding: string, jobId?: string) {
    if (!this.binding(binding)) throw Error('binding_missing')
    if (jobId && this.get(jobId).bindingId !== binding) throw Error('pilot_scope_mismatch')
    return pilotReport(this.db, binding, jobId)
  }
  metrics(binding: string) {
    const data = this.db
      .prepare(
        'SELECT kind,value FROM (SELECT id,kind,value FROM measurements WHERE scope=? ORDER BY id DESC LIMIT 10000) ORDER BY kind,value',
      )
      .all(binding)
    const groups = new Map<string, number[]>()
    for (const r of data) {
      const k = String(r.kind),
        items = groups.get(k) ?? []
      items.push(Number(r.value))
      groups.set(k, items)
    }
    return Object.fromEntries(
      [...groups].map(([k, items]) => [
        k,
        {
          count: items.length,
          total: items.reduce((a, b) => a + b, 0),
          p50: items[Math.ceil(items.length * 0.5) - 1],
          p95: items[Math.ceil(items.length * 0.95) - 1],
        },
      ]),
    )
  }
}

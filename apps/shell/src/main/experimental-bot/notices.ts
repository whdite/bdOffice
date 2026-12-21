import { createHash } from 'node:crypto'
import type { DatabaseSync, SQLOutputValue } from 'node:sqlite'
import type { BotNotice, BotNoticeKind, BotNoticePage } from '@genoffice/project-store/bot-board'

const hash = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex')
const schema = `CREATE TABLE delivery(
  seq INTEGER PRIMARY KEY AUTOINCREMENT,key TEXT NOT NULL UNIQUE,bot TEXT NOT NULL REFERENCES bots(id),
  item TEXT REFERENCES items(id),kind TEXT NOT NULL,title TEXT NOT NULL,body TEXT NOT NULL,
  created INTEGER NOT NULL,due INTEGER NOT NULL,signature TEXT NOT NULL,
  delivered INTEGER NOT NULL DEFAULT 0,obsolete INTEGER NOT NULL DEFAULT 0)`

function notice(r: Record<string, SQLOutputValue>): BotNotice {
  return {
    id: String(r.key),
    sequence: Number(r.seq),
    kind: String(r.kind) as BotNoticeKind,
    title: String(r.title),
    body: String(r.body),
    itemId: r.item === null ? null : String(r.item),
    createdAt: Number(r.created),
    dueAt: Number(r.due),
    read: !!r.seen,
  }
}

/** Delivery is a Host fact. Reading a notification is a separate fact for each device. */
export class BotNotices {
  constructor(
    private readonly db: DatabaseSync,
    private readonly now: () => number,
  ) {
    const columns = db.prepare('PRAGMA table_info(delivery)').all()
    db.exec('BEGIN IMMEDIATE')
    try {
      if (!columns.length) db.exec(schema)
      else if (!columns.some((c) => c.name === 'seq')) {
        db.exec('ALTER TABLE delivery RENAME TO delivery_v0')
        db.exec(schema)
        db.exec(`INSERT INTO delivery(seq,key,bot,item,kind,title,body,created,due,signature,delivered,obsolete)
          SELECT d.rowid,d.key,d.bot,d.item,'legacy',json_extract(i.record,'$.title'),'',
          json_extract(i.record,'$.updatedAt'),json_extract(i.record,'$.updatedAt'),'',d.delivered,d.delivered
          FROM delivery_v0 d JOIN items i ON i.id=d.item ORDER BY d.rowid;
          DROP TABLE delivery_v0`)
      }
      db.exec(`CREATE INDEX IF NOT EXISTS bot_delivery_due ON delivery(delivered,due);
        CREATE INDEX IF NOT EXISTS bot_notice_feed ON delivery(bot,due DESC,seq DESC);
        CREATE TABLE IF NOT EXISTS notice_reads(key TEXT NOT NULL REFERENCES delivery(key) ON DELETE CASCADE,
          viewer TEXT NOT NULL,at INTEGER NOT NULL,PRIMARY KEY(key,viewer)); COMMIT`)
    } catch (e) {
      db.exec('ROLLBACK')
      throw e
    }
  }
  private append(
    bot: string,
    key: string,
    kind: BotNoticeKind,
    title: string,
    body: string,
    item: string | null,
    at?: number,
  ): BotNotice {
    const signature = hash([bot, kind, title, body, item, at ?? null])
    const previous = this.db.prepare('SELECT *,0 AS seen FROM delivery WHERE key=?').get(key)
    if (previous) {
      if (previous.kind !== 'legacy' && previous.signature !== signature)
        throw new Error('bot_event_conflict')
      if (previous.kind === 'message' && previous.obsolete)
        throw new Error('bot_notification_cancelled')
      return notice(previous)
    }
    const now = this.now()
    if (at !== undefined && (!Number.isSafeInteger(at) || at <= now || at > 8_640_000_000_000_000))
      throw new Error('bot_invalid_time')
    const row = this.db
      .prepare(
        `INSERT INTO delivery(key,bot,item,kind,title,body,created,due,signature)
      VALUES(?,?,?,?,?,?,?,?,?) RETURNING *,0 AS seen`,
      )
      .get(key, bot, item, kind, title, body, now, at ?? now, signature)!
    return notice(row)
  }
  forTask(
    bot: string,
    item: {
      id: string
      revision: number
      title: string
      details: string
      state: string
      reason?: string
    },
    kind: BotNoticeKind,
  ): void {
    const body =
      kind === 'result'
        ? item.reason === 'collaboration_ready'
          ? 'Bot 已完成协作部分，请查看结果并继续处理剩余事项。'
          : item.state === 'completed'
            ? '办公任务已完成。打开办公会话查看结果。'
            : '办公任务需要跟进。打开办公会话查看原因。'
        : kind === 'attention'
          ? item.reason === 'waiting_attachment'
            ? '任务等待附件原件。可在待办中匹配本地文件，文件就绪后自动继续。'
            : '办公任务需要你的回复。打开办公会话继续处理。'
          : item.details.slice(0, 1000)
    this.append(bot, hash([item.id, item.revision, kind]), kind, item.title, body, item.id)
  }
  message(
    bot: string,
    request: string,
    title: string,
    body: string,
    itemId?: string,
    at?: number,
  ): BotNotice {
    if (itemId && !this.db.prepare('SELECT 1 FROM items WHERE id=? AND bot=?').get(itemId, bot))
      throw new Error('bot_item_not_found')
    return this.append(
      bot,
      hash([bot, 'message', request]),
      'message',
      title,
      body,
      itemId ?? null,
      at,
    )
  }
  scheduled(bot: string): BotNotice[] {
    return this.db
      .prepare(
        "SELECT *,0 AS seen FROM delivery WHERE bot=? AND kind='message' AND due>? AND delivered=0 AND obsolete=0 ORDER BY due,seq LIMIT 40",
      )
      .all(bot, this.now())
      .map(notice)
  }
  cancelScheduled(bot: string, key: string): void {
    const row = this.db
      .prepare(
        "SELECT due,obsolete,delivered FROM delivery WHERE key=? AND bot=? AND kind='message'",
      )
      .get(key, bot)
    if (!row) throw new Error('bot_notice_not_found')
    if (row.obsolete) return
    if (row.delivered || Number(row.due) <= this.now())
      throw new Error('bot_notification_already_due')
    this.db
      .prepare('UPDATE delivery SET obsolete=1,delivered=1 WHERE key=? AND bot=?')
      .run(key, bot)
  }
  pending(): Array<{ key: string; bot: string; notice: BotNotice }> {
    return this.db
      .prepare(
        'SELECT *,0 AS seen FROM delivery WHERE delivered=0 AND due<=? ORDER BY due,seq LIMIT 100',
      )
      .all(this.now())
      .map((r) => ({ key: String(r.key), bot: String(r.bot), notice: notice(r) }))
  }
  delivered(key: string): void {
    this.db.prepare('UPDATE delivery SET delivered=1 WHERE key=?').run(key)
  }
  nextDue(): number | null {
    const t = this.db.prepare('SELECT MIN(due) AS t FROM delivery WHERE delivered=0').get()?.t
    return t == null ? null : Number(t)
  }
  supersede(item: string): void {
    this.db
      .prepare(
        "UPDATE delivery SET delivered=1,obsolete=1 WHERE item=? AND kind IN ('incoming','attention','reminder','legacy')",
      )
      .run(item)
  }
  unread(bot: string, viewer: string): number {
    return Number(
      this.db
        .prepare(
          `SELECT count(*) AS n FROM delivery d WHERE d.bot=? AND d.obsolete=0 AND d.due<=?
      AND NOT EXISTS(SELECT 1 FROM notice_reads r WHERE r.key=d.key AND r.viewer=?)`,
        )
        .get(bot, this.now(), viewer)!.n,
    )
  }
  page(bot: string, viewer: string, before?: number): BotNoticePage {
    const cursor =
      before === undefined
        ? null
        : this.db.prepare('SELECT due FROM delivery WHERE seq=? AND bot=?').get(before, bot)
    if (before !== undefined && !cursor) throw new Error('bot_notice_not_found')
    const rows = this.db
      .prepare(
        `SELECT d.*, (d.obsolete OR r.key IS NOT NULL) AS seen FROM delivery d
      LEFT JOIN notice_reads r ON r.key=d.key AND r.viewer=? WHERE d.bot=? AND d.due<=? AND NOT (d.kind='message' AND d.obsolete=1) AND (? IS NULL OR (d.due,d.seq)<(?,?))
      ORDER BY d.due DESC,d.seq DESC LIMIT 31`,
      )
      .all(viewer, bot, this.now(), before ?? null, cursor?.due ?? 0, before ?? 0)
    const notices = rows.slice(0, 30).map(notice)
    return {
      notices,
      unread: this.unread(bot, viewer),
      nextBefore: rows.length > 30 ? notices.at(-1)!.sequence : null,
    }
  }
  latestUnread(bot: string, viewer: string) {
    const r = this.db
      .prepare(
        `SELECT key,due,seq FROM delivery d WHERE bot=? AND due<=? AND obsolete=0
      AND NOT EXISTS(SELECT 1 FROM notice_reads r WHERE r.key=d.key AND r.viewer=?) ORDER BY due DESC,seq DESC LIMIT 1`,
      )
      .get(bot, this.now(), viewer)
    return r ? { id: String(r.key), at: Number(r.due), sequence: Number(r.seq) } : null
  }
  read(bot: string, viewer: string, key: string): void {
    if (
      !this.db
        .prepare('SELECT 1 FROM delivery WHERE bot=? AND key=? AND due<=?')
        .get(bot, key, this.now())
    )
      throw new Error('bot_notice_not_found')
    this.db.prepare('INSERT OR IGNORE INTO notice_reads VALUES(?,?,?)').run(key, viewer, this.now())
    if (viewer === 'desktop') this.delivered(key)
  }
}

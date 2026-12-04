import { createHash, timingSafeEqual } from 'node:crypto'
import { createServer, type IncomingMessage, type Server } from 'node:http'
import type { IncomingEvent } from './store'
import { BOT_FILE_LIMIT, sha256 } from './files'
import { validWechatAccountId, WECHAT_HEARTBEAT_TTL_MS } from '../../shared/wechat-observations'

const MAX_BODY = 128 * 1024
const requestErrorStatus = new Map<string, number>([
  ['account_forbidden', 403],
  ['unknown_attachment', 404],
  ['bot_event_conflict', 409],
  ['event_too_large', 413],
])
type Fields = Record<string, unknown>
const fields = (x: unknown): Fields =>
  x !== null && typeof x === 'object' && !Array.isArray(x) ? (x as Fields) : {}
const clean = (v: unknown, limit: number) => (typeof v === 'string' ? v.trim().slice(0, limit) : '')
function id(v: unknown): string {
  const s = typeof v === 'number' && Number.isSafeInteger(v) ? String(v) : v
  return typeof s === 'string' && s.length <= 300 && !/\p{Cc}/u.test(s) ? s.trim() : ''
}
function accountId(value: unknown): string {
  const account = id(value)
  if (!validWechatAccountId(account)) throw new Error('invalid_account')
  return account
}
function accountOf(data: Fields): string {
  const claims = [data.account_id, data.account_wxid, data.accountId]
    .filter((v) => v != null && v !== '')
    .map(accountId)
  if (new Set(claims).size > 1) throw new Error('account_mismatch')
  return claims[0] ?? ''
}

/** The inbound shape used by whale_girl. Account may be bound in the bridge URL, including on old senders. */
export function inbound(raw: unknown, boundAccount = ''): IncomingEvent {
  const root = fields(raw),
    b = { ...root, ...fields(root.data) }
  const claimed = accountOf(b)
  if (boundAccount && claimed && claimed !== boundAccount) throw new Error('account_mismatch')
  const account = boundAccount || claimed
  const chat = id(b.chat_id ?? b.chatId ?? b.room_id ?? b.conversation_id)
  const messageId = id(b.msg_id ?? b.message_id ?? b.messageId ?? b.msgId)
  const sender = id(b.sender_id ?? b.user_id ?? b.senderId)
  const rawText = b.text ?? b.content ?? ''
  if (
    typeof rawText !== 'string' ||
    rawText.length > 16_000 ||
    !account ||
    !chat ||
    !messageId ||
    !sender
  )
    throw new Error('invalid_event')
  const input = b.attachments ?? []
  if (!Array.isArray(input) || input.length > 16) throw new Error('invalid_attachments')
  const attachments = input.map((a, index) => {
    const body = fields(a),
      name = clean(body.name ?? body.filename, 240)
    if (!name) throw new Error('invalid_attachment')
    const sourceId = id(body.id ?? body.sourceId) || `${messageId}#${index}`
    const hash = body.sha256
    if (hash !== undefined && (typeof hash !== 'string' || !/^[0-9a-f]{64}$/u.test(hash)))
      throw new Error('invalid_attachment_digest')
    return { name, sourceId, ...(typeof hash === 'string' ? { sha256: hash } : {}) }
  })
  const text = rawText.trim()
  if (!text && !attachments.length) throw new Error('empty_event')
  const conversationName = clean(b.chat_title ?? b.chatTitle ?? b.room_name, 300)
  const senderName = clean(b.senderName ?? b.sender_name ?? b.nickname, 240)
  const rawTime = b.create_time ?? b.created_at ?? b.timestamp
  const numeric =
    typeof rawTime === 'number' || (typeof rawTime === 'string' && /^\d{10,13}$/u.test(rawTime))
      ? Number(rawTime)
      : NaN
  const sourceTime = Number.isFinite(numeric)
    ? numeric < 1e11
      ? numeric * 1000
      : numeric
    : typeof rawTime === 'string' && /(?:Z|[+-]\d{2}:\d{2})$/u.test(rawTime)
      ? Date.parse(rawTime)
      : NaN
  return {
    account,
    chat,
    sender,
    messageId,
    text,
    attachments,
    replyTo: id(b.reply_to_id ?? b.replyTo),
    ...(conversationName ? { conversationName } : {}),
    ...(senderName ? { senderName } : {}),
    ...(Number.isSafeInteger(sourceTime) && sourceTime > 0 && sourceTime <= 8_640_000_000_000_000
      ? { sentAt: sourceTime }
      : {}),
  }
}

async function read(req: IncomingMessage, limit: number): Promise<Buffer> {
  const chunks: Buffer[] = []
  let bytes = 0
  for await (const chunk of req) {
    bytes += chunk.length
    if (bytes > limit) throw new Error('event_too_large')
    chunks.push(Buffer.from(chunk))
  }
  return Buffer.concat(chunks)
}

export class WechatInput {
  private server?: Server
  constructor(private readonly now: () => number = Date.now) {}
  async start(
    port: number,
    token: string,
    accept: (event: IncomingEvent) => { id: string | null; duplicate: boolean },
    heartbeat: (account: string, online: boolean) => void,
    attachment: (
      account: string,
      chat: string,
      source: string,
      bytes: Buffer,
      checkAccess: () => void,
    ) => Promise<void>,
    access?: {
      accountForToken(token: string): string | undefined
      allowed(account: string): boolean
    },
  ): Promise<number> {
    const hash = (s: string) => createHash('sha256').update(s).digest()
    const expected = hash(token)
    // An unqualified legacy payload has no account field. Only the same
    // authenticated HTTP connection can inherit its heartbeat's identity.
    const bindings = new WeakMap<
      IncomingMessage['socket'],
      { account: string; seen: number; verified?: number }
    >()
    const noteAccount = (
      socket: IncomingMessage['socket'],
      account: string,
      heartbeat: boolean,
    ) => {
      const prior = bindings.get(socket),
        now = this.now(),
        fresh = prior && now - prior.seen < WECHAT_HEARTBEAT_TTL_MS
      if (fresh && prior.account !== account) {
        // Multiplexed bridges must supply an explicit account on every message.
        bindings.set(socket, { account: '', seen: now })
      } else {
        bindings.set(socket, {
          account,
          seen: now,
          verified: heartbeat ? now : fresh ? prior.verified : undefined,
        })
      }
    }
    const server = createServer(async (req, res) => {
      const reply = (status: number, body: unknown) => {
        res.writeHead(status, {
          'Content-Type': 'application/json; charset=utf-8',
          'Cache-Control': 'no-store',
        })
        res.end(JSON.stringify(body))
      }
      if (req.headers.origin !== undefined) {
        reply(403, { ok: false })
        return
      }
      if (
        req.method === 'GET' &&
        /^\/(?:accounts\/[^/?]+\/)?healthz(?:\?[^#]*)?$/u.test(req.url ?? '')
      ) {
        // The upstream bridge requires this wire identifier before sending its first heartbeat.
        const up = this.server === server
        reply(up ? 200 : 503, { ok: up, up, service: 'whale-girl', implementation: 'bigdogoffice' })
        return
      }
      if (req.method !== 'POST') {
        reply(405, { ok: false })
        return
      }
      // Browser origins never own the machine-local receiver credential.
      const supplied =
        req.headers['x-bot-token'] ?? req.headers.authorization?.replace(/^Bearer /u, '')
      if (typeof supplied !== 'string') {
        reply(403, { ok: false })
        return
      }
      try {
        if (this.server !== server) throw new Error('bot_receiver_inactive')
        const shared = timingSafeEqual(expected, hash(supplied))
        const owner = shared ? '' : access?.accountForToken(supplied)
        if (owner === undefined) throw new Error('account_forbidden')
        const checkAccount = (account: string) => {
          if (this.server !== server) throw new Error('bot_receiver_inactive')
          if (!shared && (owner !== account || access?.accountForToken(supplied) !== owner))
            throw new Error('account_forbidden')
          if (access?.allowed(account) === false) throw new Error('account_forbidden')
        }
        const url = new URL(req.url ?? '/', 'http://127.0.0.1')
        const upload = /^\/accounts\/([^/]+)\/attachments\/([^/]+)$/u.exec(url.pathname)
        if (upload) {
          const account = accountId(decodeURIComponent(upload[1]!)),
            source = id(decodeURIComponent(upload[2]!)),
            chat = id(url.searchParams.get('chat_id')),
            hash = url.searchParams.get('sha256')
          if (!account || !source || !chat || !hash || !/^[0-9a-f]{64}$/u.test(hash))
            throw new Error('invalid_attachment')
          checkAccount(account)
          const bytes = await read(req, BOT_FILE_LIMIT)
          if (this.server !== server) {
            reply(503, { ok: false })
            return
          }
          if (sha256(bytes) !== hash) throw new Error('invalid_attachment_digest')
          checkAccount(account)
          await attachment(account, chat, source, bytes, () => checkAccount(account))
          reply(200, { ok: true, status: 'available', sha256: hash })
          return
        }
        const match = /^(?:\/accounts\/([^/]+))?\/(webhook\/wechat|api\/bridge\/heartbeat)$/u.exec(
          url.pathname,
        )
        if (!match) {
          reply(404, { ok: false })
          return
        }
        const account = match[1] ? accountId(decodeURIComponent(match[1])) : owner
        if (account) checkAccount(account)
        const payload = JSON.parse((await read(req, MAX_BODY)).toString('utf8')) as unknown
        if (this.server !== server) {
          reply(503, { ok: false })
          return
        }
        if (match[2] === 'api/bridge/heartbeat') {
          const data = { ...fields(payload), ...fields(fields(payload).data) }
          const claimed = accountOf(data)
          if ((account && claimed && account !== claimed) || !(account || claimed))
            throw new Error('invalid_account')
          const identity = account || claimed,
            online = data.account_ok !== false && data.listener !== false
          checkAccount(identity)
          heartbeat(identity, online)
          if (online) noteAccount(req.socket, identity, true)
          else bindings.delete(req.socket)
          reply(200, {
            ok: true,
            webhookPath: `/accounts/${encodeURIComponent(identity)}/webhook/wechat`,
          })
          return
        }
        const legacy = req.headers['x-whale-bridge'] === '1'
        let bound = account
        if (legacy && !bound) {
          const data = { ...fields(payload), ...fields(fields(payload).data) }
          if (!accountOf(data)) {
            const peer = bindings.get(req.socket)
            if (
              peer?.verified === undefined ||
              !peer.account ||
              this.now() - peer.verified >= WECHAT_HEARTBEAT_TTL_MS
            ) {
              reply(409, {
                ok: false,
                status: 'account_binding_required',
                accountWebhookPath: '/accounts/{accountId}/webhook/wechat',
              })
              return
            }
            bound = peer.account
          }
        }
        const event = inbound(payload, bound)
        checkAccount(event.account)
        const receipt = accept(event)
        if (legacy) noteAccount(req.socket, event.account, false)
        reply(receipt.duplicate || legacy ? 200 : 202, {
          ok: true,
          status: receipt.duplicate ? 'duplicate' : 'accepted',
          itemId: receipt.id,
        })
      } catch (e) {
        const error = e instanceof Error ? e.message : 'invalid_event'
        const invalid =
          e instanceof SyntaxError ||
          e instanceof URIError ||
          /^(?:invalid_|empty_event|account_mismatch)/u.test(error)
        reply(requestErrorStatus.get(error) ?? (invalid ? 400 : 503), { ok: false })
      }
    })
    server.requestTimeout = 10_000
    server.headersTimeout = 8_000
    this.server = server
    try {
      await new Promise<void>((resolve, reject) => {
        server.once('error', reject)
        server.listen(port, '127.0.0.1', () => {
          server.removeListener('error', reject)
          resolve()
        })
      })
      const address = server.address()
      if (!address || typeof address === 'string') throw new Error('bot_receiver_unavailable')
      return address.port
    } catch (e) {
      this.stop()
      throw e
    }
  }
  stop(): void {
    const server = this.server
    this.server = undefined
    if (server) {
      server.close()
      server.closeAllConnections()
    }
  }
}

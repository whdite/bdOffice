import { newRequestId } from './state.mjs'

export const supportsBotBoard = (caps) =>
  [
    'bot.homes',
    'bot.open',
    'bot.board',
    'bot.add',
    'bot.decide',
    'bot.session',
    'bot.item',
    'bot.notices',
    'bot.readNotice',
  ].every((m) => caps?.methods?.includes(m))
const transient = new Set([
  'NETWORK_ERROR',
  'HOST_OFFLINE',
  'STALE_CONNECTION',
  'REMOTE_HOST_OFFLINE',
  'TIMEOUT',
  'UNAUTHORIZED',
  'TOKEN_EXPIRED',
  'REQUEST_FAILED',
])
export class MobileBotClient {
  constructor(client, durable) {
    this.client = client
    this.durable = durable
    this.sending = new Map()
    const v = durable.value
    v.botPending ??= {}
    v.botViews ??= {}
    v.botLastHomes ??= {}
    v.botSignals ??= {}
  }
  owner() {
    return JSON.stringify([this.client.hostId || this.client.base, this.client.deviceId])
  }
  scope(session) {
    return JSON.stringify([this.owner(), session])
  }
  lastHome() {
    return this.durable.value.botLastHomes[this.owner()]
  }
  rememberHome(home) {
    this.durable.value.botLastHomes[this.owner()] = home
    this.durable.save()
  }
  async open(known) {
    const owner = this.owner()
    const home = known || (await this.client.rpc('bot.open', {}))
    if (owner !== this.owner()) throw new Error('STALE_CONNECTION')
    this.rememberHome(home)
    return home
  }
  async homes() {
    const owner = this.owner()
    const r = await this.client.rpc('bot.homes', {})
    if (owner !== this.owner()) throw new Error('STALE_CONNECTION')
    if (r.enabled === false) {
      if (this.lastHome()) {
        delete this.durable.value.botLastHomes[owner]
        this.durable.save()
      }
      return null
    }
    return Array.isArray(r?.homes) ? r.homes : []
  }
  signal(home, deliver) {
    if (!home.latest || !home.unread) return false
    const key = this.scope(home.sessionId),
      v = this.durable.value.botSignals,
      old = v[key],
      n = home.latest
    if (old && (old.at > n.at || (old.at === n.at && old.sequence >= n.sequence))) return false
    if (!deliver(n)) return false
    v[key] = { at: n.at, sequence: n.sequence }
    this.durable.save()
    return true
  }
  viewKey(session, filters) {
    return JSON.stringify([
      this.scope(session),
      filters.lane || '',
      filters.source || '',
      filters.search || '',
    ])
  }
  cached(session, filters) {
    return this.durable.value.botViews[this.viewKey(session, filters)]
  }
  async board(session, filters = {}) {
    const owner = this.owner(),
      r = await this.client.rpc('bot.board', { sessionId: session, ...filters })
    if (owner !== this.owner()) throw new Error('STALE_CONNECTION')
    if (!filters.offset) {
      const views = this.durable.value.botViews,
        key = this.viewKey(session, filters)
      delete views[key]
      views[key] = { at: Date.now(), page: r }
      const keys = Object.keys(views)
      for (const k of keys.slice(0, Math.max(0, keys.length - 12))) delete views[k]
      if (this.durable.saveViews) this.durable.saveViews()
      else this.durable.save()
    }
    return r
  }
  async mutate(session, method, params) {
    const owner = this.owner(),
      signature = JSON.stringify(params),
      pending = this.durable.value.botPending
    const itemSlot = JSON.stringify([owner, session, method, params.itemId || ''])
    const slot =
      method === 'bot.add' && pending[itemSlot]?.signature !== signature
        ? JSON.stringify([owner, session, method, signature])
        : itemSlot
    const old = pending[slot]
    if (old && old.signature !== signature) throw new Error('bot_pending_request')
    if (!old) {
      pending[slot] = { owner, session, method, params, signature, requestId: newRequestId() }
      try {
        this.durable.save()
      } catch (e) {
        delete pending[slot]
        throw e
      }
    }
    return this.transmit(slot)
  }
  transmit(slot) {
    if (this.sending.has(slot)) return this.sending.get(slot)
    const commands = this.durable.value.botPending,
      command = commands[slot]
    if (!command || command.owner !== this.owner())
      return Promise.reject(new Error('STALE_CONNECTION'))
    const settle = () => {
      if (commands[slot]?.requestId === command.requestId) {
        delete commands[slot]
        try {
          this.durable.save()
        } catch (e) {
          commands[slot] = command
          throw e
        }
      }
    }
    const operation = Promise.resolve()
      .then(() => {
        if (command.owner !== this.owner()) throw new Error('STALE_CONNECTION')
        return this.client.rpc(command.method, {
          sessionId: command.session,
          ...command.params,
          requestId: command.requestId,
        })
      })
      .then(
        (value) => {
          settle()
          return value
        },
        (error) => {
          const code = error?.code || error?.message
          // A definitive Host response closes the intent. A lost response must retain its ID.
          if (
            code &&
            (code.startsWith('bot_') ||
              [
                'INVALID_REQUEST',
                'SESSION_INACTIVE',
                'SESSION_NOT_FOUND',
                'METHOD_NOT_SUPPORTED',
              ].includes(code)) &&
            !transient.has(code)
          )
            settle()
          throw error
        },
      )
      .finally(() => this.sending.delete(slot))
    this.sending.set(slot, operation)
    return operation
  }
  async recover() {
    const commands = this.durable.value.botPending,
      owner = this.owner()
    for (const [key, entry] of Object.entries(commands)) {
      if (owner !== this.owner()) return
      if (entry.owner === owner) {
        try {
          await this.transmit(key)
        } catch (error) {
          if (commands[key]) throw error
        }
      }
    }
  }
}
export function botError(e) {
  const code = e?.code || e?.message
  return (
    {
      bot_disabled: '请先在电脑的「设置 → 实验功能」开启大狗 Bot。',
      bot_home_required: '此待办属于另一个 Bot 主页，请重新打开。',
      bot_revision_changed: '这项待办已更新，已重新同步。',
      bot_item_closed: '这项待办已结束。',
      bot_event_conflict: '请求标识已用于另一项操作。',
      bot_item_running: '这项工作已在办理。',
      bot_item_not_found: '待办已不存在。',
      bot_notice_not_found: '这条通知已不存在。',
      bot_session_missing: '这项待办还没有办公会话。',
      bot_invalid_time: '请选择未来的提醒时间。',
      bot_pending_request: '这项操作正在等待电脑回执。',
      METHOD_NOT_SUPPORTED: '电脑版本尚未提供 Bot 看板。',
      STALE_CONNECTION: '连接已切换，请重新打开。',
      NETWORK_ERROR: '连接中断，重新连接后会核对已提交操作。',
      HOST_OFFLINE: '电脑暂时离线。',
      LEASE_EXPIRED: '会话归属已变化，请重新连接当前执行电脑。',
    }[code] || '暂时无法同步 Bot，请刷新重试。'
  )
}

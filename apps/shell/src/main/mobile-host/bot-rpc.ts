import { createHash } from 'node:crypto'
import { z } from 'zod'
import type { ManagedSessionMeta, SessionActor } from '@genoffice/project-store'
import type { BotHost } from '../experimental-bot/host'
import {
  boardQuery,
  botId,
  chooseTodo,
  createTodo,
  noticeCursor,
} from '../experimental-bot/contracts'

export type MobileBotPort = Pick<
  BotHost,
  | 'mobileHomes'
  | 'mobileEnabled'
  | 'mobileHome'
  | 'mobileBoard'
  | 'mobileItem'
  | 'mobileSession'
  | 'mobileAdd'
  | 'mobileDecide'
  | 'mobileNotices'
  | 'mobileReadNotice'
>
export const MOBILE_BOT_METHODS = [
  'bot.homes',
  'bot.open',
  'bot.board',
  'bot.item',
  'bot.session',
  'bot.add',
  'bot.decide',
  'bot.notices',
  'bot.readNotice',
] as const
const scoped = z.strictObject({ sessionId: botId })
const item = scoped.extend({ itemId: botId })
function parse<T>(schema: z.ZodType<T>, value: unknown): T {
  const result = schema.safeParse(value)
  if (!result.success) throw new Error('bot_invalid_request')
  return result.data
}
function active(meta: ManagedSessionMeta): string {
  if (meta.state !== 'active' || meta.purpose !== 'bot' || meta.source?.type !== 'workspace')
    throw new Error('bot_home_required')
  return meta.source.sessionId ?? meta.id
}
/** Both paired transports terminate here. The device principal and the home
 * Session come from Host authentication, never from phone-supplied bot IDs. */
export async function mobileBotRpc(
  method: string,
  params: Record<string, unknown>,
  actor: SessionActor,
  port: MobileBotPort,
  session: (id: string) => ManagedSessionMeta,
  authorizeWrite?: (id: string) => Promise<void>,
): Promise<unknown> {
  if (!actor.permissions.includes('sessions:read')) throw new Error('bot_access_denied')
  if (method === 'bot.homes') {
    parse(z.strictObject({}), params)
    if (!port.mobileEnabled()) return { enabled: false, homes: [] }
    const homes = port.mobileHomes(actor.deviceId).flatMap((h) => {
      try {
        const meta = session(h.sessionId)
        active(meta)
        return [{ ...h, title: meta.title, projectId: meta.projectId }]
      } catch {
        return []
      }
    })
    return { enabled: true, homes }
  }
  if (method === 'bot.open') {
    parse(z.strictObject({}), params)
    if (!actor.permissions.includes('sessions:write')) throw new Error('bot_access_denied')
    const home = await port.mobileHome()
    active(session(home.sessionId))
    return home
  }
  const sid = parse(botId, params.sessionId)
  const resolve = () => active(session(sid))
  let home = resolve()
  const key = (request: string) =>
    createHash('sha256')
      .update(JSON.stringify([actor.principalId, actor.deviceId, sid, method, request]))
      .digest('hex')
  if (method === 'bot.add' || method === 'bot.decide') {
    if (!actor.permissions.includes('sessions:write')) throw new Error('bot_access_denied')
    const { sessionId: _sid, ...input } = params
    if (method === 'bot.add') {
      const command = parse(createTodo, input)
      await authorizeWrite?.(sid)
      home = resolve()
      return port.mobileAdd(home, { ...command, requestId: key(command.requestId) })
    }
    const command = parse(chooseTodo.required({ requestId: true }), input)
    await authorizeWrite?.(sid)
    home = resolve()
    return port.mobileDecide(home, { ...command, requestId: key(command.requestId) })
  }
  if (method === 'bot.board') {
    const { sessionId: _sid, ...filter } = params
    return port.mobileBoard(home, parse(boardQuery, filter), actor.deviceId)
  }
  if (method === 'bot.item') return port.mobileItem(home, parse(item, params).itemId)
  if (method === 'bot.session') {
    const result = await port.mobileSession(home, parse(item, params).itemId)
    resolve()
    active(session(result.id))
    return { sessionId: result.id, title: result.title }
  }
  if (method === 'bot.notices')
    return port.mobileNotices(
      home,
      actor.deviceId,
      parse(scoped.extend({ before: noticeCursor.optional() }), params).before,
    )
  if (method === 'bot.readNotice') {
    port.mobileReadNotice(
      home,
      actor.deviceId,
      parse(scoped.extend({ noticeId: botId }), params).noticeId,
    )
    return { acknowledged: true }
  }
  throw new Error('bot_method_not_supported')
}

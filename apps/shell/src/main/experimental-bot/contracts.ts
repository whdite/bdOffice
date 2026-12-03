import { z } from 'zod'
import { BOT_LANES } from '@genoffice/project-store/bot-board'

export const botId = z.string().regex(/^[a-z0-9_-]{1,128}$/i)
export const botRevision = z.number().int().nonnegative()
export const botTime = z.number().int().positive().max(8_640_000_000_000_000)
export const createTodo = z.strictObject({
  requestId: botId,
  title: z.string().trim().min(1).max(4000),
  remindAt: botTime.optional(),
})
export const chooseTodo = z.strictObject({
  itemId: botId,
  revision: botRevision,
  choice: z.enum(['self', 'collaborate', 'delegate', 'snooze', 'dismiss', 'complete']),
  instructions: z.string().trim().max(4000).optional(),
  remindAt: botTime.optional(),
  requestId: botId.optional(),
})
export const boardQuery = z.strictObject({
  lane: z.enum(BOT_LANES).optional(),
  source: z.enum(['local', 'wechat']).optional(),
  search: z.string().trim().max(200).optional(),
  offset: z.number().int().nonnegative().max(1_000_000).optional(),
  limit: z.number().int().min(1).max(40).optional(),
})
export const noticeCursor = z.number().int().positive().max(Number.MAX_SAFE_INTEGER)

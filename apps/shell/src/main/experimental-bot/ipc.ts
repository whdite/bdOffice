import { BrowserWindow, clipboard, dialog, ipcMain, type IpcMainInvokeEvent } from 'electron'
import { extname } from 'node:path'
import { z } from 'zod'
import { BOT_CHANNELS } from '../../shared/bot-api'
import type { AgentInput } from '../../shared/workspace-agent-api'
import type { BotHost } from './host'
import { wechatQuerySchema } from './wechat-observation'
import { validWechatAccountId } from '../../shared/wechat-observations'
import {
  botId as id,
  botRevision as revision,
  createTodo,
  chooseTodo,
  noticeCursor,
} from './contracts'

const add = createTodo.extend({ botId: id })
const decide = chooseTodo.extend({ botId: id })
const profile = z.strictObject({
  botId: id,
  revision,
  purpose: z.string().trim().max(2000),
  memory: z.string().trim().max(8000),
})
const config = z
  .strictObject({
    enabled: z.boolean().optional(),
    receiving: z.boolean().optional(),
    desktopWatch: z.boolean().optional(),
  })
  .refine(
    (v) =>
      (v.enabled !== undefined || v.receiving !== undefined || v.desktopWatch !== undefined) &&
      !(v.enabled === false && (v.receiving === true || v.desktopWatch === true)) &&
      !(v.receiving === false && v.desktopWatch === true),
  )
const title = z.string().trim().min(1).max(180)
const rule = z.discriminatedUnion('kind', [
  z.strictObject({
    kind: z.literal('daily'),
    title,
    time: z.string().regex(/^([01]\d|2[0-3]):[0-5]\d$/u),
  }),
  z.strictObject({
    kind: z.literal('wechat'),
    title,
    keyword: z.string().trim().min(1).max(150),
    account: z.string().trim().max(300),
    conversation: z.string().trim().max(300),
  }),
])

export function registerBotIpc(
  host: () => BotHost,
  guard: (event: IpcMainInvokeEvent) => void,
  parseInput: (input: unknown) => AgentInput,
  takeOpen: (details?: unknown) => boolean | 'home' | 'notices' | null,
  subscribe: (event: IpcMainInvokeEvent, session: string) => Promise<void>,
): void {
  const handle = (channel: string, action: (...args: unknown[]) => unknown) => {
    ipcMain.handle(channel, (event, ...args: unknown[]) => {
      guard(event)
      return action(...args)
    })
  }
  handle(BOT_CHANNELS.settings, () => host().settings())
  handle(BOT_CHANNELS.captureWechat, (bot, seq) =>
    host().captureWechat(id.parse(bot), noticeCursor.parse(seq)),
  )
  handle(BOT_CHANNELS.openResult, (bot, item, rev, index) =>
    host().openResult(
      id.parse(bot),
      id.parse(item),
      revision.parse(rev),
      z.number().int().min(0).max(15).parse(index),
    ),
  )
  handle(BOT_CHANNELS.cancelNotification, (bot, key) =>
    host().cancelNotification(id.parse(bot), id.parse(key)),
  )
  handle(BOT_CHANNELS.notices, (bot, before) =>
    host().notices(id.parse(bot), noticeCursor.optional().parse(before)),
  )
  handle(BOT_CHANNELS.readNotice, (bot, key) => host().readNotice(id.parse(bot), id.parse(key)))
  handle(BOT_CHANNELS.wechat, (bot, query) =>
    host().wechatView(id.parse(bot), query === undefined ? null : wechatQuerySchema.parse(query)),
  )
  handle(BOT_CHANNELS.takeOpen, takeOpen)
  handle(BOT_CHANNELS.configure, (v) => host().configure(config.parse(v)))
  const accountId = z.string().trim().refine(validWechatAccountId, 'bot_invalid_wechat_account')
  const binding = z.strictObject({ receiverId: id, accountId })
  handle(BOT_CHANNELS.setWechatAccount, (receiver, account, action) =>
    host().setWechatAccount(
      id.parse(receiver),
      accountId.parse(account),
      z.enum(['bind', 'unbind']).parse(action),
    ),
  )
  handle(BOT_CHANNELS.copyConnection, (input) =>
    clipboard.writeText(host().connection(binding.optional().parse(input))),
  )
  ipcMain.handle(BOT_CHANNELS.attachFile, (event, b: unknown, i: unknown, s: unknown) => {
    guard(event)
    return host().attachLocal(
      id.parse(b),
      id.parse(i),
      z.string().min(1).max(350).parse(s),
      async (name) => {
        const parent = BrowserWindow.fromWebContents(event.sender)
        const options: Electron.OpenDialogOptions = {
          properties: ['openFile'],
          filters: [{ name, extensions: [extname(name).slice(1).toLowerCase()] }],
        }
        const result = await (parent
          ? dialog.showOpenDialog(parent, options)
          : dialog.showOpenDialog(options))
        return result.canceled ? undefined : result.filePaths[0]
      },
    )
  })
  handle(BOT_CHANNELS.home, () => host().home())
  handle(BOT_CHANNELS.add, (v) => host().add(add.parse(v)))
  handle(BOT_CHANNELS.decide, (v) => host().decide(decide.parse(v)))
  handle(BOT_CHANNELS.profile, (v) => host().profile(profile.parse(v)))
  handle(BOT_CHANNELS.undoProfile, (b, r) => host().undoProfile(id.parse(b), revision.parse(r)))
  handle(BOT_CHANNELS.addRule, (b, key, r) =>
    host().addRule(id.parse(b), id.parse(key), rule.parse(r)),
  )
  handle(BOT_CHANNELS.controlRule, (b, i, r, a) =>
    host().controlRule(
      id.parse(b),
      id.parse(i),
      revision.parse(r),
      z.enum(['pause', 'resume', 'remove']).parse(a),
    ),
  )
  handle(BOT_CHANNELS.session, (b, i) => host().session(id.parse(b), id.optional().parse(i)))
  ipcMain.handle(BOT_CHANNELS.send, (event, b: unknown, s: unknown, input: unknown) => {
    guard(event)
    const session = id.parse(s)
    return host().send(id.parse(b), session, parseInput(input), () => subscribe(event, session))
  })
}

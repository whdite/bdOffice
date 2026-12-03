import { z } from 'zod'
import type { WindowFrame } from './wechat-window-feed'
import {
  WECHAT_MAX_PAGE_SIZE,
  wechatCoverageText,
  type WechatObservation,
  type VisibleWechatMessage,
  type WechatDesktopStatus,
  type WechatQuery,
} from '../../shared/wechat-observations'

export const wechatQuerySchema = z.strictObject({
  limit: z.number().int().min(1).max(WECHAT_MAX_PAGE_SIZE).optional(),
  account: z.string().trim().min(1).max(300).optional(),
  conversation: z.string().trim().min(1).max(300).optional(),
  query: z.string().trim().min(1).max(200).optional(),
  before: z.number().int().positive().max(Number.MAX_SAFE_INTEGER).optional(),
  since: z.number().int().nonnegative().max(8_640_000_000_000_000).optional(),
})
export interface DesktopWechatSnapshot {
  status: WechatDesktopStatus
  messages: VisibleWechatMessage[]
  frames?: WindowFrame[]
}
export interface DesktopWechatReader {
  /** A null query inspects connection metadata only. */
  read(query: WechatQuery | null, signal?: AbortSignal): Promise<DesktopWechatSnapshot>
  capture?(): Promise<DesktopWechatSnapshot>
  stop(): void
}
export function emptyDesktop(
  state: WechatDesktopStatus['state'] = 'not_checked',
): DesktopWechatSnapshot {
  return {
    status: { state, checkedAt: null, windows: 0, loginWindows: 0, readableWindows: 0 },
    messages: [],
  }
}

const source = /微信|wechat|weixin/iu
const inquiry =
  /查看|看[看一下]|查询|读[取一下]?|有(?:什么|哪些|没有)|最近|最新|消息|聊天记录|能否|能不能|可以|状态|连接|托管|登录|收件|listen|status|connected|hosting|recent|latest|messages?|can you (?:read|access)/iu
const unrelated =
  /(?:不要|别再|无需|不用|禁止).{0,8}(?:读|查|看|收集)|(?:don.t|do not|never) (?:read|access|look)|(?:写|生成|起草).{0,8}(?:教程|文章|新闻稿)|公众号|朋友圈|moments|official accounts?/iu
const generalWords =
  /那|再|请|帮我|替我|我想|我的|我|你|能否|能不能|可以|给我|把|查一下|查查|查看|查询|检查|看看|看一下|看|读取|读一下|读|汇总|整理|总结|一下|最近|最新|刚刚|刚才|现在|目前|已收到|收到|的|里|中|有|哪些|什么|本机|微信|消息|内容|信息|聊天记录|记录|情况|了|吗|呢|吧|都|条|几|\b(?:please|can|could|you|read|show|check|summarize|summarise|list|me|my|the|what|about|and|are|any|in|on|from|last|recent|latest|wechat|weixin|messages?|updates?|now|new|is|there)\b|[\d\s？?！!。，,.]/giu

/** Only preload text for an explicit, unfiltered request. Narrower requests
 * use the scoped tool with the model's actual account/chat/search filters. */
export type WechatRequestMode = 'recent' | 'status' | 'filtered'
export interface WechatReceipt {
  context: string
  fallback: { zh: string; en: string }
}

export function wechatFallback(
  receipt: WechatObservation,
  mode: WechatRequestMode,
): WechatReceipt['fallback'] {
  const plain = (v: string) =>
    v
      .replace(/\s+/gu, ' ')
      .trim()
      .slice(0, 240)
      .replace(/[\\`*_[\]<>]/gu, '\\$&')
  const format = (zh: boolean) => {
    const parts = [wechatCoverageText(receipt, zh) + (zh ? '。' : '.')]
    if (mode === 'filtered')
      parts.push(
        zh
          ? '本轮只核对到连接状态，指定范围的消息查询还没有回执。'
          : 'Only connection status was verified. There is no receipt for that specific search.',
      )
    if (mode === 'recent') {
      if (receipt.inbox.messages.length)
        parts.push(
          (zh ? '本地托管收件' : 'Received locally') +
            '\n\n' +
            receipt.inbox.messages
              .slice(0, 5)
              .map(
                (m) =>
                  '- ' +
                  [
                    plain(m.conversationName || m.conversation),
                    plain(m.senderName || m.sender),
                    m.observedBy === 'ocr' ? (zh ? '本机文字识别' : 'local OCR') : '',
                  ]
                    .filter(Boolean)
                    .join(' · ') +
                  ' — ' +
                  plain([m.text, ...m.attachments].filter(Boolean).join(' ')),
              )
              .join('\n'),
        )
      if (receipt.visible.length)
        parts.push(
          (zh ? '微信桌面当前可见' : 'Currently visible in WeChat') +
            '\n\n' +
            receipt.visible
              .slice(0, 5)
              .map((m) => '- ' + plain(m.conversation) + ' — ' + plain(m.text))
              .join('\n'),
        )
      if (!receipt.inbox.messages.length && !receipt.visible.length)
        parts.push(zh ? '当前查询没有可展示的消息。' : 'No messages were available for this query.')
    }
    return parts.join('\n\n')
  }
  return { zh: format(true), en: format(false) }
}
export function wechatRequestMode(text: string, previousUser = ''): WechatRequestMode | null {
  const line = text.trim()
  if (!line || line.length > 240 || unrelated.test(line) || !inquiry.test(line)) return null
  if (
    /(?:导出|工作区|本地文件|exported|workspace file)/iu.test(line) &&
    /\.(?:docx?|xlsx?|pdf|txt|md)\b/iu.test(line)
  )
    return null
  const general = line.replace(generalWords, '') === ''
  const direct = source.test(line)
  const continuation =
    !direct &&
    source.test(previousUser) &&
    /^(?:那|再|请|帮我|看|查|最近|最新|what about|show|and|the latest)/iu.test(line) &&
    general
  if (!direct && !continuation) return null
  if (
    /(?:状态|连接|开启|已登录|托管了吗|能不能|能否|能读|可(?:以)?(?:读|访)|can you|connected|status|available)/iu.test(
      line,
    ) &&
    !/(?:最近|最新|last|recent|latest)/iu.test(line)
  )
    return 'status'
  if (general && /最近|最新|收到|刚刚|刚才|消息|聊天记录|recent|latest|messages?/iu.test(line)) {
    // Explicit numeric windows and time phrases must be passed to the query
    // tool, not substituted with a default unfiltered page.
    if (!/\d|今天|昨天|从|since|before/iu.test(line)) return 'recent'
  }
  return 'filtered'
}

export function wechatResponseCorrection(
  mode: WechatRequestMode | null,
  answer: string,
  searched: boolean,
): string | null {
  if (!mode) return null
  if (
    /我(?:没有接入微信客户端|无法(?:直接)?读取微信)[。！.!]|(?:只能|需要|请先).{0,18}导出.{0,12}(?:聊天|微信)|\bi (?:can(?:not|'t)|am unable to) (?:read|access) wechat[.!]/iu.test(
      answer,
    )
  )
    return 'Use the verified local WeChat observation for this request. State which sources are available and what they contain. If empty, report that result and its connection or login status. Do not substitute an unsupported blanket denial or a file export.'
  if (mode === 'filtered' && !searched)
    return 'This was a scoped WeChat content query. Call bot.recent_wechat with the requested filters before summarizing. Report only source-backed matches or the actual empty result.'
  return null
}

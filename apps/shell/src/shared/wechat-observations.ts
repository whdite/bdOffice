/** Read receipts for a local Bot home. Bridge events and visible desktop rows
 * have different identities and timestamps and must remain distinguishable. */
export const WECHAT_RETENTION_DAYS = 7
export const WECHAT_HEARTBEAT_TTL_MS = 120_000
export const WECHAT_PAGE_SIZE = 8
export const WECHAT_MAX_PAGE_SIZE = 20
export const WECHAT_EXCERPT = 800

export interface WechatBridgeAccount {
  accountId: string
  status: 'waiting' | 'online' | 'offline'
}

/** Account IDs are round-tripped as one encoded URL path segment. */
export function validWechatAccountId(value: string): boolean {
  return (
    value.length > 0 &&
    value.length <= 300 &&
    value === value.trim() &&
    value !== '.' &&
    value !== '..' &&
    !/[\p{Cc}\p{Cs}]/u.test(value)
  )
}

export interface WechatQuery {
  limit?: number
  account?: string
  conversation?: string
  query?: string
  before?: number
  since?: number
}
export interface WechatMessage {
  sequence: number
  itemId?: string
  messageId: string
  account: string
  conversation: string
  sender: string
  conversationName?: string
  senderName?: string
  sentAt?: number
  receivedAt: number
  text: string
  truncated: boolean
  attachments: string[]
  observedBy?: 'uia' | 'ocr'
}
export interface WechatPage {
  messages: WechatMessage[]
  nextBefore: number | null
}
export type WechatDesktopState =
  | 'not_checked'
  | 'unsupported'
  | 'not_running'
  | 'login_required'
  | 'no_visible_chat'
  | 'render_only'
  | 'visible_chat'
  | 'unavailable'
export interface WechatDesktopStatus {
  state: WechatDesktopState
  checkedAt: number | null
  windows: number
  loginWindows: number
  readableWindows: number
}
export interface VisibleWechatMessage {
  window: string
  conversation: string
  kind: 'text' | 'attachment'
  text: string
  truncated: boolean
  method?: 'uia' | 'ocr'
}
export interface WechatWindowFeedStatus {
  state: 'starting' | 'watching' | 'waiting_window' | 'unavailable' | 'external'
  windows: number
  methods: Array<'uia' | 'ocr'>
}
export interface WechatObservation {
  receiver: 'off' | 'other_workspace' | 'listening' | 'unavailable'
  onlineAccounts: string[]
  boundAccounts: WechatBridgeAccount[]
  retainedCount: number
  lastReceivedAt: number | null
  retentionDays: number
  desktop: WechatDesktopStatus
  inbox: WechatPage
  visible: VisibleWechatMessage[]
  windowFeed?: WechatWindowFeedStatus
}

export function windowFeedText(feed: WechatWindowFeedStatus, zh: boolean): string {
  switch (feed.state) {
    case 'watching':
      return zh
        ? `正在跟踪 ${feed.windows} 个可见会话${feed.methods.includes('ocr') ? '（含本机文字识别）' : ''}`
        : `Watching ${feed.windows} visible chat(s)${feed.methods.includes('ocr') ? ' with local OCR' : ''}`
    case 'starting':
      return zh ? '正在连接本机微信窗口' : 'Connecting to local WeChat windows'
    case 'waiting_window':
      return zh ? '等待可见的微信会话窗口' : 'Waiting for a visible WeChat conversation'
    case 'unavailable':
      return zh
        ? '当前窗口未提供可确认的聊天区域'
        : 'The current window has no verified chat region'
    case 'external':
      return zh ? '正在使用已上报账号的桥接消息' : 'Using the reporting bridge'
  }
}

export function wechatCoverageText(receipt: WechatObservation, zh: boolean): string {
  const boundCount = receipt.boundAccounts?.length ?? receipt.onlineAccounts.length
  const receiver = {
    off: ['本机微信托管已关闭', 'Local WeChat hosting is off'],
    other_workspace: ['接收端归属另一个工作区', 'The receiver belongs to another workspace'],
    unavailable: ['本机接收端暂不可用', 'Local receiver unavailable'],
    listening: boundCount
      ? [
          `接收端已就绪，已绑定 ${boundCount} 个桥接账号，${receipt.onlineAccounts.length} 个在线`,
          `Receiver ready · ${boundCount} bound bridge account(s), ${receipt.onlineAccounts.length} online`,
        ]
      : ['接收端已就绪，等待桥接账号绑定', 'Receiver ready · waiting for a bridge account'],
  }
  const desktop = {
    not_checked: ['', ''],
    unsupported: ['', ''],
    not_running: ['当前未检测到微信客户端', 'No WeChat client detected'],
    login_required: [
      '当前可见的是微信登录窗口，请在客户端完成登录',
      'The client is showing its sign-in window',
    ],
    no_visible_chat: [
      '尚无可辨认的微信会话，可以在客户端打开目标聊天',
      'Open the target chat in WeChat to make its messages visible',
    ],
    render_only: [
      '已检测到微信渲染窗口，当前未取得可核验的聊天区域',
      'WeChat is rendering a window without a verified chat region',
    ],
    visible_chat: ['已识别当前打开的微信会话', 'An open WeChat conversation was detected'],
    unavailable: ['微信桌面状态暂不可用', 'WeChat desktop status is unavailable'],
  }
  const i = zh ? 0 : 1
  return [
    receiver[receipt.receiver][i],
    receipt.windowFeed && windowFeedText(receipt.windowFeed, zh),
    desktop[receipt.desktop.state][i],
    zh
      ? `本工作区近 ${receipt.retentionDays} 天已接收 ${receipt.retainedCount} 条`
      : `${receipt.retainedCount} received in this workspace in ${receipt.retentionDays} days`,
  ]
    .filter(Boolean)
    .join(' · ')
}

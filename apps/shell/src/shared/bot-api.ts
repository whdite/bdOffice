import type { AgentInput, AgentSessionSummary, WorkspaceDescriptor } from './workspace-agent-api'
import type {
  WechatBridgeAccount,
  WechatObservation,
  WechatQuery,
  WechatWindowFeedStatus,
} from './wechat-observations'

import type { BotChoice, BotItem, BotNoticePage } from '@genoffice/project-store/bot-board'
export type {
  BotChoice,
  BotItem,
  BotAttachment,
  BotItemState,
} from '@genoffice/project-store/bot-board'

export interface BotSettings {
  enabled: boolean
  attention: number
  receiving: boolean
  endpoint?: string
  receiveError?: string
  accounts: string[]
  boundAccounts: WechatBridgeAccount[]
  receiverId?: string
  desktopWatch?: boolean
  windowFeed?: WechatWindowFeedStatus
}
export interface BotProfile {
  purpose: string
  memory: string
  revision: number
  canUndo: boolean
}
export type BotRuleSpec =
  | { kind: 'daily'; title: string; time: string }
  | { kind: 'wechat'; title: string; keyword: string; account: string; conversation: string }
export type BotRule = BotRuleSpec & {
  id: string
  active: boolean
  nextAt: number | null
  revision: number
}
export interface BotHome {
  id: string
  workspace: WorkspaceDescriptor
  session: AgentSessionSummary
  profile: BotProfile
  items: BotItem[]
  rules: BotRule[]
  unreadNotices: number
}
export interface BotApi {
  notices(
    botId: string,
    before?: number,
  ): Promise<BotNoticePage & { scheduled?: BotNoticePage['notices'] }>
  cancelNotification(botId: string, noticeId: string): Promise<void>
  captureWechat(botId: string, sequence: number): Promise<BotItem>
  openResult(botId: string, itemId: string, revision: number, index: number): Promise<void>
  readNotice(botId: string, noticeId: string): Promise<void>
  wechat(botId: string, query?: WechatQuery): Promise<WechatObservation>
  settings(): Promise<BotSettings>
  configure(input: {
    enabled?: boolean
    receiving?: boolean
    desktopWatch?: boolean
  }): Promise<BotSettings>
  setWechatAccount(
    receiverId: string,
    accountId: string,
    action: 'bind' | 'unbind',
  ): Promise<BotSettings>
  copyConnection(binding?: { receiverId: string; accountId: string }): Promise<void>
  attachFile(botId: string, itemId: string, sourceId: string): Promise<boolean>
  home(): Promise<BotHome>
  add(input: {
    botId: string
    requestId: string
    title: string
    remindAt?: number
  }): Promise<BotItem>
  decide(input: {
    botId: string
    itemId: string
    revision: number
    choice: BotChoice
    instructions?: string
    remindAt?: number
    requestId?: string
  }): Promise<BotItem>
  profile(input: {
    botId: string
    revision: number
    purpose: string
    memory: string
  }): Promise<BotProfile>
  undoProfile(botId: string, revision: number): Promise<BotProfile>
  addRule(botId: string, requestId: string, rule: BotRuleSpec): Promise<BotRule>
  controlRule(
    botId: string,
    id: string,
    revision: number,
    action: 'pause' | 'resume' | 'remove',
  ): Promise<void>
  session(botId: string, itemId?: string): Promise<AgentSessionSummary>
  send(botId: string, sessionId: string, input: AgentInput): Promise<void>
  onChanged(callback: () => void): () => void
  onOpen(callback: () => void): () => void
  takeOpen(): Promise<boolean>
  takeDestination?(): Promise<'home' | 'notices' | null>
}
export const BOT_CHANNELS = {
  captureWechat: 'bigdog-bot:capture-wechat',
  openResult: 'bigdog-bot:open-result',
  cancelNotification: 'bigdog-bot:cancel-notification',
  notices: 'bigdog-bot:notices',
  readNotice: 'bigdog-bot:read-notice',
  wechat: 'bigdog-bot:wechat-observation',
  settings: 'bigdog-bot:settings',
  configure: 'bigdog-bot:configure',
  copyConnection: 'bigdog-bot:copy-connection',
  setWechatAccount: 'bigdog-bot:wechat-account',
  home: 'bigdog-bot:home',
  add: 'bigdog-bot:add',
  decide: 'bigdog-bot:decide',
  profile: 'bigdog-bot:profile',
  undoProfile: 'bigdog-bot:undo-profile',
  session: 'bigdog-bot:session',
  addRule: 'bigdog-bot:add-rule',
  controlRule: 'bigdog-bot:control-rule',
  attachFile: 'bigdog-bot:attach-file',
  send: 'bigdog-bot:send',
  changed: 'bigdog-bot:changed',
  open: 'bigdog-bot:open',
  takeOpen: 'bigdog-bot:take-open',
} as const

declare global {
  interface Window {
    bigDogBot?: BotApi
  }
}

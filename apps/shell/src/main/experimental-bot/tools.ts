import type { AgentToolCall, AgentToolDef, ToolExecution } from '@genoffice/agent-core'
import { workspaceToolPolicy } from '../workspace-agent/tool-catalog'

/** Bot runs can operate local Office files. Machine control, arbitrary CLI and
 * remote delivery aren't capabilities of the inbound connector. */
export function botOfficeTool(name: string, registeredOfficeTool: boolean): boolean {
  if (name === 'agent.update_plan' || name === 'context.read_file') return true
  if (!registeredOfficeTool) return false
  const policy = workspaceToolPolicy(name)
  if (policy.access === 'shell' || policy.capability === 'web' || name === 'pptx.regenerate_slide')
    return false
  if (['docx', 'pptx', 'xlsx', 'pdf', 'markdown', 'html'].includes(policy.capability)) return true
  return [
    'workspace.list',
    'workspace.list_files',
    'workspace.search',
    'workspace.search_files',
    'workspace.open',
    'workspace.open_file',
    'workspace.file_info',
    'workspace.get_file',
    'workspace.read_file',
    'workspace.get_file_metadata',
    'office.inspect',
    'office.edit',
    'office.save',
    'office.export',
  ].includes(name)
}

export const BOT_TOOLS: AgentToolDef[] = [
  {
    name: 'bot.notify',
    description:
      'Notify the owner in the Bot notification center and on their paired phone. Use for a requested reminder or an update that requires attention. Task completion and requests for input already create notifications. Omit at for immediate delivery. To schedule delivery, supply an ISO 8601 time with an explicit time zone. The receipt confirms that the notification was recorded.',
    inputSchema: {
      type: 'object',
      properties: {
        title: { type: 'string' },
        body: { type: 'string' },
        itemId: { type: 'string', description: 'Optional ID of a local Bot task' },
        at: { type: 'string' },
      },
      required: ['title'],
      additionalProperties: false,
    },
  },
  {
    name: 'bot.list_notifications',
    description: 'Read recent local Bot notifications for this workspace.',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
  },
  {
    name: 'bot.wechat_status',
    description:
      'Read the current workspace’s actual local WeChat hosting status, visible desktop availability, bridge accounts and retained inbox coverage. Use this for connection or capability questions.',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
  },
  {
    name: 'bot.recent_wechat',
    description:
      'Read or search recent WeChat content for the local owner. Includes ordinary messages and attachment names, even when no task was created. Returns retained incoming records newest received first, plus separately labelled currently visible chat rows when available. Call before describing messages.',
    inputSchema: {
      type: 'object',
      properties: {
        limit: {
          type: 'integer',
          minimum: 1,
          maximum: 20,
          description: 'Maximum messages per source; defaults to 8.',
        },
        account: { type: 'string', description: 'Exact hosted account ID, inbox only.' },
        conversation: {
          type: 'string',
          description: 'Exact conversation ID or displayed conversation title.',
        },
        query: { type: 'string', description: 'Literal text or attachment-name search.' },
        before: {
          type: 'integer',
          description: 'Exclusive inbox cursor from nextBefore; inbox only.',
        },
        since: {
          type: 'integer',
          description: 'Earliest received time in Unix milliseconds; inbox only.',
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'bot.daily_digest',
    description:
      'Schedule a daily summary of this bot’s open tasks, delivered locally, only on the owner’s request. Time is HH:mm on this computer.',
    inputSchema: {
      type: 'object',
      properties: { title: { type: 'string' }, time: { type: 'string' } },
      required: ['title', 'time'],
      additionalProperties: false,
    },
  },
  {
    name: 'bot.list_tasks',
    description: 'Read this bot’s local tasks, reminders and decisions.',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
  },
  {
    name: 'bot.add_task',
    description:
      'Record an owner-requested local task. For a reminder include an absolute ISO date and time with timezone. Return the stored receipt before promising a reminder.',
    inputSchema: {
      type: 'object',
      properties: {
        title: { type: 'string' },
        remindAt: { type: 'string', description: 'ISO 8601 with Z or an explicit offset' },
      },
      required: ['title'],
      additionalProperties: false,
    },
  },
  {
    name: 'bot.remember',
    description:
      'Save a short, lasting workspace preference when the local owner explicitly asks to remember it. Keep deadlines in bot.add_task.',
    inputSchema: {
      type: 'object',
      properties: { note: { type: 'string' } },
      required: ['note'],
      additionalProperties: false,
    },
  },
]
export const isBotReadTool = (name: string): boolean =>
  name === 'bot.list_tasks' ||
  name === 'bot.list_notifications' ||
  name === 'bot.wechat_status' ||
  name === 'bot.recent_wechat'
export type BotToolRunner = (
  session: string,
  turn: string,
  call: AgentToolCall,
  signal?: AbortSignal,
  observed?: (mode: 'status' | 'recent', fallback: { zh: string; en: string }) => void,
) => Promise<ToolExecution>

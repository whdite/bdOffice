import { botChoices } from '@genoffice/project-store/bot-board'
import type { PetBoard, PetBoardCommand } from '../../shared/desktop-pet-api'
import type { BotHost } from '../experimental-bot/host'

export type PetBot = Pick<BotHost, 'home' | 'add' | 'decide'>

/** Resolve the Bot and workspace in the main process. Never return source chats or credentials. */
export async function readPetBoard(
  bot: PetBot,
  command: PetBoardCommand,
  check: (workspace: string) => void,
  focusId?: string,
): Promise<PetBoard> {
  let home = await bot.home()
  check(home.workspace.id)
  if (command.kind !== 'list') {
    if (command.kind === 'add') {
      const { title, requestId, remindAt } = command
      await bot.add({ botId: home.id, title, requestId, ...(remindAt ? { remindAt } : {}) })
    } else {
      const { itemId, revision, requestId, kind } = command
      const item = home.items.find((row) => row.id === itemId && row.revision === revision)
      if (!item || !botChoices(item).includes(kind)) throw new Error('bot_revision_changed')
      await bot.decide({ botId: home.id, itemId, revision, requestId, choice: kind })
    }
    home = await bot.home()
    check(home.workspace.id)
  }
  const open = home.items.filter((row) => row.state !== 'dismissed' && row.state !== 'completed')
  if (focusId) open.sort((a, b) => Number(b.id === focusId) - Number(a.id === focusId))
  return {
    total: open.length,
    items: open.slice(0, 12).map((row) => {
      const allowed = botChoices(row)
      return {
        id: row.id,
        title: row.title.slice(0, 180),
        revision: row.revision,
        remindAt: row.remindAt,
        action: allowed.includes('self')
          ? 'self'
          : allowed.includes('complete')
            ? 'complete'
            : 'open',
      }
    }),
  }
}

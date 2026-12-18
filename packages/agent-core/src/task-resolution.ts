import type { AgentSessionPhase } from './session'

/** Read-only projection of one committed ledger transition. Never conveys authority to edit. */
export interface TaskResolution {
  taskId: string
  revision: number
  state: 'completed' | 'failed' | 'waiting_user' | 'paused' | 'cancelled' | 'interrupted'
  reason?: string
  question?: string
  /** Only names for which the host checked the current disk version against a writer receipt. */
  savedFiles: string[]
  pendingFiles: string[]
}

export function sessionPhaseForTask(result: TaskResolution): AgentSessionPhase {
  switch (result.state) {
    case 'completed':
      return 'idle'
    case 'failed':
      return 'error'
    default:
      return result.state
  }
}

/** Use the same host verdict for the displayed text and the next model turn. */
export function taskResultText(
  result: TaskResolution,
  text: string,
  zh: boolean,
  verifiedFallback = false,
): string {
  if (result.state === 'waiting_user') return result.question || text
  if (result.state === 'cancelled' || result.state === 'paused')
    return result.state === 'paused'
      ? zh
        ? '任务已暂停。'
        : 'Task paused.'
      : zh
        ? '任务已停止。'
        : 'Task stopped.'
  const names = (values: string[]) =>
    values
      .slice(0, 6)
      .map((name) => name.replace(/[\r\n]/g, ' '))
      .join(zh ? '、' : ', ')
  const saved = result.savedFiles.length
    ? (zh ? '已保存并核对 ' : 'Saved and verified ') + names(result.savedFiles)
    : ''
  if (result.state === 'completed')
    return text.trim()
      ? text
      : saved ||
          (zh ? '工具已执行，请查看步骤和结果。' : 'Tools finished. See the steps for results.')
  if (result.reason === 'task_output_truncated' || result.reason === 'task_stream_incomplete')
    return [
      text.trimEnd(),
      zh
        ? '回复未完整接收。请从中断处继续。'
        : 'The response is incomplete. Continue from the interruption.',
    ]
      .filter(Boolean)
      .join('\n\n')
  if (result.state === 'interrupted')
    return zh
      ? '任务已中断。请核对已执行的操作后再继续。'
      : 'Task interrupted. Review prior effects before continuing.'
  if (verifiedFallback && text.trim()) return text
  const pending = result.pendingFiles.length
    ? (zh ? '未确认交付 ' : 'Delivery unconfirmed for ') + names(result.pendingFiles)
    : ''
  const detail =
    result.reason === 'operation_not_completed'
      ? zh
        ? '部分操作未完成，请查看执行步骤。'
        : 'Some actions did not complete. Check the steps.'
      : zh
        ? '交付结果尚未核实，请查看任务详情。'
        : 'Delivery could not be verified. Check the task details.'
  return [saved, pending || detail].filter(Boolean).join('\n\n')
}

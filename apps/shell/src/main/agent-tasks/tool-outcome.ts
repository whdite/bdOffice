import type { ToolExecution, ToolEffect } from '@genoffice/agent-core'
import type { Action, QueueState } from '@genoffice/office-core'
import type { TaskStepStart } from './assistant-store'

// This decision never starts an executor. The store's atomic claim is still
// required, even when both implementations return 'claim'.
export function taskDispatch(q: QueueState): Action {
  if (!q.sessionActive) return 'wait_session'
  if (q.fileEntry) return q.waitingFile ? 'defer' : 'wait_editor'
  return q.running || q.sessionBusy ? 'defer' : 'claim'
}

/** The document adapter's structured write receipt also exists in pre-1.0.4 ledgers.
 * A positive acknowledgement prevents replay. Saved bytes and delivery checks remain separate. */
export function acknowledgedLocalWrite(result: ToolExecution): boolean {
  if (result.isError || result.denied || result.mutated !== true || result.externalEffect)
    return false
  try {
    const receipt = JSON.parse(result.output)
    return receipt?.ok === true && Number.isSafeInteger(receipt.changed) && receipt.changed > 0
  } catch {
    return false
  }
}

export function taskToolEffect(
  recovery: TaskStepStart['recovery'],
  result: ToolExecution,
  changed: boolean,
  complete: boolean,
): ToolEffect {
  if (recovery === 'repeat_read' || result.denied) return 'not_applied'
  if (result.externalEffect === 'unknown' || result.effect === 'unknown') return 'unknown'
  if (result.externalEffect === 'applied' || result.effect === 'applied') return 'applied'
  if (result.effect === 'not_applied' || result.externalEffect === 'not_applied')
    return 'not_applied'
  // For a registered local editor, mutated is the executor's acknowledgement. It is independent
  // of finding a comparable diff and of the later save/acceptance receipts.
  if (recovery === 'verify_effect' && result.mutated === true && !result.isError) return 'applied'
  if (complete && changed) return 'applied'
  if (recovery === 'verify_effect' && complete && !result.mutated) return 'not_applied'
  if (recovery === 'user_reconcile' && !result.isError)
    return result.mutated ? 'applied' : 'not_applied'
  return 'unknown'
}

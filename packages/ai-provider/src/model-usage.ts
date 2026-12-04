import type { AgentTokenUsage } from '@genoffice/agent-core'

export interface ModelUsageReceipt {
  source: 'api' | 'account'
  provider: string
  model: string
  usage?: AgentTokenUsage | undefined
}

let recorder: ((receipt: ModelUsageReceipt) => void) | undefined

/** The desktop host owns the profile and storage. Standalone library calls need no store. */
export function setModelUsageRecorder(next?: (receipt: ModelUsageReceipt) => void): void {
  recorder = next
}
export function modelUsageRecordingEnabled(): boolean {
  return !!recorder
}

export function recordModelUsage(receipt: ModelUsageReceipt): void {
  try {
    recorder?.(receipt)
  } catch {
    // Local statistics must never turn a completed model response into a retry.
  }
}

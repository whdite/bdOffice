import type { AgentMessage } from './types'
import type { AgentTaskExecution } from './task-execution'

export interface AgentSessionBudget {
  /** Version 2 represents an unrestricted local turn count or duration with zero. */
  limitsVersion?: 2
  maxTurns: number
  maxHistory: number
  runTimeoutMs: number
  compaction: false | { maxBytes: number; keepRecentBytes: number; disableLlmSummary?: boolean }
}
export type AgentSessionPhase =
  'idle' | 'running' | 'cancelled' | 'error' | 'interrupted' | 'waiting_user' | 'paused'
export interface AgentSessionSnapshot {
  version: 1
  messages: AgentMessage[]
  budget: AgentSessionBudget
  phase: AgentSessionPhase
  updatedAt: string
  pendingInput?: string
  resolution?: import('./task-resolution').TaskResolution
}
/** A host-owned conversation store; it never executes restored tools. */
export interface AgentSessionPersistence {
  /** Optional Shell task ownership for an editor conversation. */
  taskExecution?(): AgentTaskExecution | undefined
  newConversation?(): Promise<void>
  available?(): boolean
  prepare(signal: AbortSignal): Promise<AgentSessionSnapshot | null>
  save(snapshot: AgentSessionSnapshot): void | Promise<void>
}
export const DEFAULT_MAX_TURNS = 0
export const AGENT_RUN_TIMEOUT_MS = 0

export function limitReached(used: number, limit: number): boolean {
  return limit > 0 && used >= limit
}

/** Old releases persisted their defaults in every conversation. Other saved budgets remain explicit. */
export function legacyDefaultLimits(
  turns: number,
  ms: number,
  workspace: boolean,
  history?: number,
): boolean {
  if (ms !== 600_000) return false
  if (!workspace) return turns === 100 && (history === undefined || history === 40)
  return (
    (turns === 16 && (history === undefined || history === 60)) ||
    (turns === 32 && (history === undefined || history === 80))
  )
}

export function upgradeStoredSessionBudget(budget: AgentSessionBudget): AgentSessionBudget {
  if (budget.limitsVersion === 2) return budget
  const legacy = [true, false].some((workspace) =>
    legacyDefaultLimits(budget.maxTurns, budget.runTimeoutMs, workspace, budget.maxHistory),
  )
  return {
    ...budget,
    limitsVersion: 2,
    ...(legacy ? { maxTurns: DEFAULT_MAX_TURNS, runTimeoutMs: AGENT_RUN_TIMEOUT_MS } : {}),
  }
}

export const sessionBudget = (workspace = false): AgentSessionBudget => ({
  limitsVersion: 2,
  maxTurns: DEFAULT_MAX_TURNS,
  maxHistory: workspace ? 80 : 40,
  runTimeoutMs: AGENT_RUN_TIMEOUT_MS,
  compaction: { maxBytes: 256 * 1024, keepRecentBytes: 96 * 1024 },
})

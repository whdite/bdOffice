import type { EffortPreference, ReasoningCatalog } from '@genoffice/ai-provider/browser'
/** Local, vendor-owned agent runtimes that can use an existing subscription. */
import type {
  AgentTokenUsage,
  AgentToolCall,
  AgentToolDef,
  ToolExecution,
} from '@genoffice/agent-core'
export type RuntimeProviderId = 'claude' | 'codex'

/** `api` keeps the existing direct API-key provider path. */
export type AgentRuntimeSelection = 'api' | RuntimeProviderId

export type RuntimeProviderPhase =
  | 'not-installed'
  | 'installing'
  | 'preparing'
  | 'signed-out'
  | 'authenticating'
  | 'ready'
  | 'error'
  | 'blocked'

export interface RuntimeProviderCapabilities {
  streamingText: boolean
  imageInput: boolean
  /** Structured Office tool calls routed back through the Harness registry. */
  officeTools: boolean
}

export const TEXT_ONLY_RUNTIME_CAPABILITIES: Readonly<RuntimeProviderCapabilities> = {
  streamingText: true,
  imageInput: false,
  officeTools: false,
}

export const OFFICE_RUNTIME_CAPABILITIES: Readonly<RuntimeProviderCapabilities> = {
  streamingText: true,
  imageInput: false,
  officeTools: true,
}

export interface RuntimeGenerateOptions {
  tools: AgentToolDef[]
  /** Executed by AgentLoop through the normal registry/approval/review path. */
  executeTool(call: AgentToolCall): Promise<ToolExecution>
}

export interface ProviderStatus {
  id: RuntimeProviderId
  label: string
  phase: RuntimeProviderPhase
  installed: boolean
  authenticated: boolean
  ready: boolean
  capabilities: RuntimeProviderCapabilities
  version?: string
  accountLabel?: string
  plan?: string
  limits?: RuntimeUsageWindow[]
  defaultModel?: string
  selectedModel?: string
  models?: string[]
  enabledModels?: string[]
  reasoningCatalog?: ReasoningCatalog
  selectedEffort?: EffortPreference
  error?: string
  /** Human-readable vendor-policy boundary. Never contains credentials. */
  blockedReason?: string
  policyUrl?: string
}
/** Filter saved choices through the current account's advertised catalog. */
export function accountModelIds(status: ProviderStatus) {
  const enabled = new Set(status.enabledModels)
  const current = status.selectedModel || status.defaultModel
  return status.models?.filter((id) => id === current || enabled.has(id)) ?? []
}
export interface RuntimeUsageWindow {
  bucket?: string
  window: 'primary' | 'secondary'
  usedPercent: number
  durationMinutes?: number
  resetsAt?: number
}

export type ModelEvent =
  | { type: 'usage'; usage: AgentTokenUsage }
  | { type: 'text-delta'; text: string }
  | { type: 'tool-call'; id: string; name: string; input: Record<string, unknown> }
  | { type: 'status'; status: 'starting' | 'streaming' | 'cancelling' }
  | { type: 'done'; stopReason?: string }
  | { type: 'error'; error: string }

/**
 * Common boundary for vendor-owned local runtimes.
 *
 * OAuth credentials deliberately do not appear anywhere in this interface:
 * the official runtime owns token storage, refresh, subscription checks, and
 * upstream protocols.
 */
export interface RuntimeProvider {
  readonly id: RuntimeProviderId
  readonly capabilities: RuntimeProviderCapabilities
  detect(): Promise<boolean>
  install(): Promise<void>
  login(): Promise<void>
  selectModel?(model: string, enabledModels?: string[]): Promise<void>
  selectEffort?(model: string, effort: EffortPreference): Promise<void>
  status(includeLimits?: boolean): Promise<ProviderStatus>
  generate(prompt: string, options?: RuntimeGenerateOptions): AsyncIterable<ModelEvent>
  cancel(): Promise<void>
  /** Separate official connection for nested editor requests; credentials stay vendor-owned. */
  fork?(): RuntimeProvider
  dispose?(): Promise<void>
}

export interface RuntimeProvidersSnapshot {
  selection: AgentRuntimeSelection
  providers: ProviderStatus[]
}

export const RUNTIME_PROVIDER_CHANNELS = {
  snapshot: 'runtime-provider:snapshot',
  connect: 'runtime-provider:connect',
  install: 'runtime-provider:install',
  login: 'runtime-provider:login',
  select: 'runtime-provider:select',
  selectModel: 'runtime-provider:select-model',
  selectEffort: 'runtime-provider:select-effort',
  logout: 'runtime-provider:logout',
} as const

export function isRuntimeProviderId(value: unknown): value is RuntimeProviderId {
  return value === 'claude' || value === 'codex'
}

export function isAgentRuntimeSelection(value: unknown): value is AgentRuntimeSelection {
  return value === 'api' || isRuntimeProviderId(value)
}

export function isRuntimeModelSelection(value: unknown): value is string {
  return (
    typeof value === 'string' &&
    value.length <= 256 &&
    [...value].every((char) => {
      const code = char.charCodeAt(0)
      return code >= 32 && code !== 127
    })
  )
}

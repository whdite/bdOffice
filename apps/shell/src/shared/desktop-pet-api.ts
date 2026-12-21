import type { AssistantTaskState } from './assistant-task-api'
import type { AssistantProfile, AssistantChecks, AssistantEdit } from './assistant-memory'
import type { ToolPermissionDecision } from './workspace-agent-api'

export type PetSize = 'small' | 'medium' | 'large'
export interface PetPreferences {
  enabled: boolean
  size: PetSize
  alerts: boolean
  suggestions?: boolean
  wandering?: boolean
}
export const DEFAULT_PET_PREFERENCES: PetPreferences = {
  enabled: false,
  size: 'medium',
  alerts: true,
}
export type PetPose =
  | 'idle'
  | 'wave'
  | 'sleep'
  | 'carry'
  | 'drag'
  | 'think'
  | 'read'
  | 'write'
  | 'wait'
  | 'done'
  | 'error'
  | 'listen'
  | 'send'
  | 'verify'
  | 'message'
  | 'reply'
  | 'remind'
  | 'pause'
  | 'land'
  | 'lie'
  | 'stretch'
  | 'scratch'
  | 'coffee'
  | 'peek'
  | 'walk'
  | 'voice'

export interface PetRect {
  x: number
  y: number
  width: number
  height: number
}
export interface PetLayout {
  dog: PetRect
  panel?: PetRect
  direction: 'above' | 'below'
}
export interface PetFile {
  id: string
  name: string
}
export type PetSource = 'selection' | 'document' | 'clipboard' | 'text'
export interface PetMaterial {
  id: string
  kind: PetSource
  label: string
  excerpt: string
}
export interface PetSuggestion {
  id: string
  kind: 'document' | 'due' | 'followUp'
  label?: string
  dueAt?: number
}
export interface PetTaskRef {
  id: string
  revision: number
}
export interface PetQuestion extends PetTaskRef {
  confirmationId: string
}
export interface PetTask extends PetTaskRef {
  attempt: number
  state: AssistantTaskState
  waitingFor?: 'approval' | 'clarification' | 'conflict'
  savedCount: number
  question?: { id: string; text: string }
  permission?: {
    id: string
    confirmationId: string
    title: string
    detail: string
    allowRound: boolean
    expiresAt?: number
  }
  saved: Array<{ name: string; artifactId?: string }>
  pending: number
}
export type PetNoticeKind =
  'bot' | 'message' | 'reminder' | 'task' | 'reply' | 'attention' | 'blocked' | 'working'
export interface PetNotice {
  id: string
  kind: PetNoticeKind
  count: number
  work?: 'think' | 'read' | 'write' | 'verify' | 'pause'
}
export type PetBoardCommand =
  | { kind: 'list' }
  | { kind: 'add'; title: string; requestId: string; remindAt?: number }
  | { kind: 'self' | 'complete'; itemId: string; revision: number; requestId: string }
export interface PetBoard {
  total: number
  items: Array<{
    id: string
    title: string
    revision: number
    remindAt: number | null
    action: 'self' | 'complete' | 'open'
  }>
}
export interface PetConversation {
  /** A host-issued binding. It changes on a workspace switch, retirement or new conversation. */
  scope: string
  workspace: string
  hasSession: boolean
  /** Only a compact, verified final answer is exposed to the expanded quick entry. */
  summary?: string
  summaryKind?: 'chat' | 'summary' | 'office'
  files: PetFile[]
  parallelFiles?: PetFile[]
  material?: PetMaterial
  task?: PetTask
  pose: PetPose
  unavailable?: boolean
}
export interface PetSnapshot extends PetConversation {
  assistantName?: string
  guide?: { id: string; profile: AssistantProfile }
  lang: string
  dark: boolean
  preferences: PetPreferences
  layout: PetLayout
  notice?: PetNotice
  suggestion?: PetSuggestion
  voiceAvailable?: boolean
  intakeError?: string
  botEnabled: boolean
  serial: number
}

export type PetCommand =
  | {
      kind: 'send'
      requestId: string
      text: string
      reply?: PetQuestion
      independent?: boolean
      materialId?: string
    }
  | { kind: 'capture'; source: Exclude<PetSource, 'text'> }
  | { kind: 'quote'; text: string }
  | { kind: 'clearMaterial' | 'acceptSuggestion' | 'dismissSuggestion'; id: string }
  | {
      kind: 'permission'
      target: PetQuestion
      permissionId: string
      decision: ToolPermissionDecision
    }
  | { kind: 'cancel'; target: PetTaskRef; attempt: number }
  | { kind: 'resume'; target: PetTaskRef }
  | { kind: 'artifact'; target: PetTaskRef; artifactId: string }
  | { kind: 'showNotice' | 'dismissNotice'; id: string }
  | { kind: 'removeFile'; id: string }
  | { kind: 'new' | 'openHome' | 'openBot' | 'chooseFiles' | 'settings' | 'retryLoad' }

export interface DesktopPetSettingsApi {
  profile(): Promise<AssistantProfile>
  saveProfile(value: AssistantEdit): Promise<AssistantProfile>
  onProfile(handler: (profile: AssistantProfile) => void): () => void
  startGuide(): Promise<void>
  read(): Promise<PetPreferences>
  configure(changes: Partial<PetPreferences>): Promise<PetPreferences>
  locate(): Promise<void>
  onChange(handler: (settings: PetPreferences) => void): () => void
}
export interface DesktopPetApi {
  checkGuide(id: string): Promise<AssistantChecks>
  finishGuide(id: string, value: AssistantEdit): Promise<AssistantProfile>
  guideAction(id: string, action: 'dismiss' | 'model'): Promise<void>
  init(): Promise<PetSnapshot>
  onState(handler: (state: PetSnapshot) => void): () => void
  command(scope: string, action: PetCommand): Promise<void>
  board(scope: string, action: PetBoardCommand): Promise<PetBoard>
  drop(scope: string, files: File[]): Promise<void>
  expand(open: boolean): Promise<void>
  fitPanel(height: number): void
  dictate(scope: string): Promise<string>
  cancelDictation(): void
  menu(): void
  pointer(passThrough: boolean): void
  drag(phase: 'start' | 'move' | 'end' | 'cancel'): void
}
export const PET_CHANNELS = {
  checkGuide: 'desktop-pet:guide-check',
  finishGuide: 'desktop-pet:guide-finish',
  guideAction: 'desktop-pet:guide-action',
  init: 'desktop-pet:init',
  state: 'desktop-pet:state',
  action: 'desktop-pet:action',
  board: 'desktop-pet:board',
  drop: 'desktop-pet:drop',
  expand: 'desktop-pet:expand',
  fitPanel: 'desktop-pet:fit-panel',
  dictate: 'desktop-pet:dictate',
  cancelDictation: 'desktop-pet:stop-dictation',
  pointer: 'desktop-pet:pointer',
  drag: 'desktop-pet:drag',
  menu: 'desktop-pet:menu',
} as const

declare global {
  interface Window {
    desktopPetSettings?: DesktopPetSettingsApi
    desktopPet?: DesktopPetApi
  }
}

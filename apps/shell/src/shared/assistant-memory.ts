/** Explicit personal memory is independent of auto-summaries and session retention. */
export interface AssistantNames {
  assistantName: string
  userName: string
}
export interface AssistantProfile extends AssistantNames {
  revision: string
  initialized: boolean
}
export type AssistantEdit = AssistantNames & { revision: string }
export interface AssistantChecks {
  workspace: boolean
  tasks: boolean
  model: 'configured' | 'missing' | 'unknown'
}

export const DEFAULT_ASSISTANT_NAME = '大狗'
export const MAX_NAME_LENGTH = 24

export function validName(input: string): boolean {
  // Only display names. No markup, control characters, bidi overrides or multiline content.
  return (
    input.length <= MAX_NAME_LENGTH &&
    (!input ||
      /^(?=.*[\p{L}\p{N}\p{Extended_Pictographic}])[\p{L}\p{N}\p{M}\p{Extended_Pictographic} .·’'_-]+$/u.test(
        input,
      ))
  )
}

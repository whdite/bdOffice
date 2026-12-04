import { explicitlyRequestsSave } from '@genoffice/agent-core'
import { randomUUID } from 'node:crypto'
import type { AssistantTaskService } from '../agent-tasks/service'
import type { WorkspaceAgentRuntime } from '../workspace-agent/service'
import type { AgentInput } from '../../shared/workspace-agent-api'

/** Both desktop IPC and the authenticated mobile adapter enter the existing M3 scheduler here. */
export async function submitAssistantMessage(
  tasks: AssistantTaskService,
  runtime: WorkspaceAgentRuntime,
  sessionId: string,
  input: AgentInput,
  waitForCompletion: boolean | 'composer' = true,
): Promise<{ taskId: string; duplicate: boolean; executionError?: string }> {
  const question =
    input.images?.length || input.instructions
      ? undefined
      : tasks.store.forSession(sessionId).find(
          (item) => item.state === 'waiting_user' && item.confirmation?.kind === 'clarification',
        )
  const requestId = input.requestId ?? randomUUID()
  const receipt = question?.confirmation
    ? tasks.answer(
        {
          taskId: question.id,
          confirmationId: question.confirmation.id,
          requestId,
          expectedRevision: question.revision,
          answer: input.text,
        },
        false,
      )
    : tasks.submit({
        requestId,
        sessionId,
        entry: 'workspace',
        input,
        document: await runtime.assistantTaskDocument(sessionId, input, tasks.bootId),
        requiredResult: explicitlyRequestsSave(input.text)
          ? 'saved_artifact'
          : (input.requiredResult ?? 'answer'),
      })
  const accepted = { taskId: receipt.task.id, duplicate: receipt.duplicate }
  try {
    if (question?.confirmation) {
      try {
        if (!receipt.duplicate) await runtime.recordTaskReply(sessionId, input.text)
      } finally {
        tasks.start()
      }
    } else if (waitForCompletion) {
      const result = await tasks.wait(receipt.task.id)
      if (result.state === 'failed' && !result.steps.length && result.reason)
        throw new Error(result.reason)
    }
  } catch (cause) {
    if (waitForCompletion !== 'composer') throw cause
    return { ...accepted, executionError: cause instanceof Error ? cause.message : String(cause) }
  }
  return accepted
}

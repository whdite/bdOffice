import { explicitlyRequestsSave } from '@genoffice/agent-core'
import { randomUUID } from 'node:crypto'
import type { AssistantTaskService } from '../agent-tasks/service'
import type { WorkspaceAgentRuntime } from '../workspace-agent/service'
import type { AgentInput } from '../../shared/workspace-agent-api'
import { taskHash } from '../agent-tasks/assistant-store'

/** Both desktop IPC and the authenticated mobile adapter enter the existing M3 scheduler here. */
export async function submitAssistantMessage(
  tasks: AssistantTaskService,
  runtime: WorkspaceAgentRuntime,
  sessionId: string,
  input: AgentInput,
  waitForCompletion: boolean | 'composer' = true,
  expectedQuestion?: { taskId: string; revision: number; confirmationId: string },
  independent = false,
  surface?: 'desktop-pet',
): Promise<{ taskId: string; duplicate: boolean; executionError?: string }> {
  const requestId = input.requestId ?? randomUUID()
  const previous = tasks.store.replyReceipt(requestId)
  if (previous) {
    tasks.store.assertVisible(previous.task.id)
    if (previous.task.sessionId !== sessionId || previous.digest !== taskHash(input))
      throw new Error('request_conflict')
    return { taskId: previous.task.id, duplicate: true }
  }
  const question = tasks.store
    .forSession(sessionId)
    .find(
      (item) =>
        item.entry === 'workspace' &&
        item.state === 'waiting_user' &&
        item.confirmation?.kind === 'clarification',
    )
  if (
    expectedQuestion &&
    (question?.id !== expectedQuestion.taskId ||
      question.revision !== expectedQuestion.revision ||
      question.confirmation?.id !== expectedQuestion.confirmationId)
  )
    throw new Error('bot_question_changed')
  if (question) {
    const submitted = tasks.store.receiptForRequest(requestId)
    if (submitted) {
      if (
        submitted.task.sessionId !== sessionId ||
        taskHash(submitted.request.input) !== taskHash(input)
      )
        throw new Error('request_conflict')
      return { taskId: submitted.task.id, duplicate: true }
    }
  }
  if (question && (input.contextId || input.references?.length))
    await runtime.validateTaskReply(
      sessionId,
      input,
      tasks.bootId,
      tasks.store.request(question.id).document,
      tasks.store.plan(question.id).lastTargets,
    )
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
        input,
      )
    : tasks.submit({
        requestId,
        sessionId,
        entry: 'workspace',
        ...(independent ? { independentIntake: true } : {}),
        ...(surface === 'desktop-pet' ? { desktopPet: true as const } : {}),
        input,
        document: await runtime.assistantTaskDocument(sessionId, input, tasks.bootId),
        requiredResult:
          !input.explorerOutput && explicitlyRequestsSave(input.text) && !runtime.isBotBoardRequest?.(sessionId, input.text)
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
      if (
        result.state === 'failed' &&
        result.reason &&
        (waitForCompletion === 'composer' || !result.steps.length)
      )
        throw new Error(result.reason)
    }
  } catch (cause) {
    if (waitForCompletion !== 'composer') throw cause
    return { ...accepted, executionError: cause instanceof Error ? cause.message : String(cause) }
  }
  return accepted
}

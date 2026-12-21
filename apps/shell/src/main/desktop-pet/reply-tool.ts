import type { AgentToolDef, ToolExecution } from '@genoffice/agent-core'
import type { WorkspaceAgentEvent } from '../../shared/workspace-agent-api'
import { MAX_PET_REPLY, validatedPetSummary } from './summary'

export const PET_SUMMARY_TOOL = 'pet.reply_summary'
export const petSummaryDefinition: AgentToolDef = {
  name: PET_SUMMARY_TOOL,
  description:
    'Optionally supply a self-contained plain-text desktop pet summary before a long Office response. Include the concrete answer, key items, numbers and unresolved issues. Does not replace the full final answer or verify a file action.',
  inputSchema: {
    type: 'object',
    properties: {
      summary: {
        type: 'string',
        minLength: 1,
        maxLength: MAX_PET_REPLY,
        description:
          'One short useful message. No lead-in ending with a colon, no links, tables, plans or internal reasoning.',
      },
    },
    required: ['summary'],
    additionalProperties: false,
  },
}
export const petReplyGuide = [
  '\nThis turn comes from the desktop pet. Answer normal conversation directly and naturally. Short replies display in full; do not call an extra tool for them.',
  'For a long report, list or table, after completing all work you may call pet.reply_summary once with a compact, standalone message in the user’s language. Name the actual categories or findings and any unresolved issue. Never give just a heading or an introduction. Do not claim success without verified results.',
  'Then provide the full useful answer in Office. The compact message is only displayed after successful completion. Never ask the user to approve the summary.',
].join('\n')

export function preparePetSummary(enabled: boolean, input: Record<string, unknown>): ToolExecution {
  if (!enabled || !validatedPetSummary(input.summary)) {
    return {
      isError: true,
      summary: 'Desktop pet summary unavailable',
      effect: 'not_applied',
      output:
        'No summary staged. Give the full final answer normally; the desktop pet can summarize it locally.',
    }
  }
  return {
    mutated: false,
    summary: 'Desktop pet reply',
    output:
      'Summary staged for this turn only. Now provide the complete final response without repeating this tool.',
  }
}

/** Only the last successful tool in the completed run can supply a summary.
 * A subsequent action or failure invalidates an earlier draft. */
export function summaryForRun(newest: readonly WorkspaceAgentEvent[], runId: string | undefined) {
  if (!runId) return
  const event = newest.find(
    (e) =>
      e.runId === runId &&
      (e.type === 'tool.started' || e.type === 'tool.completed' || e.type === 'tool.failed'),
  )
  const tool = event?.tool
  if (
    event?.type !== 'tool.completed' ||
    tool?.name !== PET_SUMMARY_TOOL ||
    tool.error ||
    tool.denied ||
    tool.skipped
  )
    return
  return validatedPetSummary(tool.input?.summary)
}

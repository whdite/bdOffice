import type { AgentMessage, AgentToolCall } from './types'

const fileReads = new Set([
  'docx.tools',
  'docx.read',
  'xlsx.read',
  'pptx.read',
  'pdf.read',
  'md.read',
  'html.read',
  'workspace.read_file',
  'context.read_file',
  'office.inspect',
])
function observational(call: AgentToolCall) {
  return (
    fileReads.has(call.name) ||
    (call.name === 'docx.call' &&
      [
        'read_blocks',
        'get_document_context',
        'list_styles',
        'read_comments',
        'read_revisions',
        'read_notes',
      ].includes(String(call.input.name)))
  )
}

/** Do not send another copy of a long identical receipt. Preserve the original result, every
 * call id and the durable ledger. Projection always starts from the current (possibly compacted)
 * history, so a reference cannot outlive the payload to which it points. */
export function projectRepeatedReads(messages: AgentMessage[]): AgentMessage[] {
  const seen = new Map<string, string>()
  const pending = new Map<string, AgentToolCall>()
  return messages.map((message) => {
    if (message.role === 'user') {
      seen.clear()
      pending.clear()
      return message
    }
    if (message.role === 'assistant') {
      for (const call of message.toolCalls ?? []) pending.set(call.id, call)
      return message
    }
    let changed = false
    const results = message.results.map((result) => {
      const call = pending.get(result.id)
      pending.delete(result.id)
      if (!call || !observational(call) || call.name !== result.name) {
        seen.clear()
        return result
      }
      if (
        result.isError ||
        result.images?.length ||
        result.output.length < 512 ||
        result.output.includes('(output truncated: too long)')
      )
        return result
      const key = JSON.stringify([result.name, call.input]) + '\u0000' + result.output
      const first = seen.get(key)
      if (!first) {
        seen.set(key, result.id)
        return result
      }
      changed = true
      return {
        ...result,
        output: JSON.stringify({
          unchanged: true,
          seeToolResult: first,
          next: 'Use this existing evidence. If a different part is needed, request a narrower range.',
        }),
      }
    })
    return changed ? { ...message, results } : message
  })
}

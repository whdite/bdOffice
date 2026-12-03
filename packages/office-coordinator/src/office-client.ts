import { readFile } from 'node:fs/promises'
import { createHmac } from 'node:crypto'
import { join } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import { localToken } from './local'
import {
  receiptSchema,
  RECEIPT_METRICS_META,
  type OfficeQuery,
  type OfficeControl,
  type OfficeSubmit,
} from './protocol'
import { ServiceProblem, type OfficePort } from './engine'

/** Task MCP is separate from the public document-tool endpoint. Its port is published by the desktop. */
export class OfficeMcpClient implements OfficePort {
  constructor(private readonly home: string) {}
  private async call(tool: string, input: Record<string, unknown>, signal: AbortSignal) {
    const { port, instance } = JSON.parse(
      await readFile(join(this.home, 'office-endpoint.json'), 'utf8'),
    )
    if (
      !Number.isInteger(port) ||
      port < 1 ||
      port > 65535 ||
      typeof instance !== 'string' ||
      !/^[a-f0-9-]{36}$/.test(instance)
    )
      throw Error('invalid_office_endpoint')
    const client = new Client({ name: 'bigdog-office-coordinator', version: '1.0' })
    const transport = new StreamableHTTPClientTransport(
      new URL('http://127.0.0.1:' + port + '/mcp'),
      {
        requestInit: {
          headers: {
            Authorization:
              'Bearer ' +
              createHmac('sha256', await localToken(this.home, 'office'))
                .update(instance)
                .digest('hex'),
          },
          redirect: 'error',
          signal,
        },
      },
    )
    try {
      await client.connect(transport)
      const result = await client.callTool(
        { name: tool, arguments: input, _meta: { [RECEIPT_METRICS_META]: true } },
        undefined,
        {
          signal,
          timeout: 60000,
        },
      )
      const content = result.content as { type: string; text?: string }[]
      const raw = content.find((c) => c.type === 'text')?.text
      if (result.isError || !raw)
        throw new ServiceProblem(
          raw ?? 'office_tool_failed',
          /scope_mismatch|request_conflict|output_name_conflict|input_(?:missing|revision_changed|template_missing)|ambiguous_input_template|stale_.*revision|STALE_TASK_APPROVAL|invalid_decision/u.test(
            raw ?? '',
          ),
        )
      const value = JSON.parse(raw)
      return value === null ? null : receiptSchema.parse(value)
    } finally {
      await transport.terminateSession().catch(() => {})
      await client.close().catch(() => {})
    }
  }
  async submit(input: OfficeSubmit, signal: AbortSignal) {
    const r = await this.call('office_task_submit', input, signal)
    if (!r) throw Error('missing_office_receipt')
    return r
  }
  get(input: OfficeQuery, signal: AbortSignal) {
    return this.call('office_task_get', input, signal)
  }
  async control(input: OfficeControl, signal: AbortSignal) {
    const r = await this.call('office_task_control', input, signal)
    if (!r) throw Error('office_task_not_found')
    return r
  }
  retire(bindingId: string, submitRequestId: string, signal: AbortSignal) {
    return this.call(
      'office_task_control',
      { bindingId, submitRequestId, action: 'retire' },
      signal,
    )
  }
}

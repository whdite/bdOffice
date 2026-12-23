import { join, resolve } from 'node:path'
import { tmpdir } from 'node:os'
import { mkdtemp, rm, stat } from 'node:fs/promises'
import {
  officeWorkflows,
  officeWorkflow,
  workflowExecution,
} from '@genoffice/agent-core/office-workflows'
import { runOfficeWorkflow } from '@genoffice/pipelines/office/workflow'
import { runTools } from '@genoffice/pipelines/office/pipeline'
import { assertAllowed, resolveInput } from '../fs'
import { assertNotOpenInGui, bigdogofficeUserDataDir } from '../gui'
import { readOpsInput } from '../ops-input'
import { parseArgs } from '../args'
import type { CommandDef } from '../registry'
import { CliError, EXIT } from '../result'
import { convertCommand } from './convert'

export const workflowCommand: CommandDef = {
  name: 'workflow',
  usage: 'workflow <tool> --ops <file.json|-> [--json]',
  summary:
    'Check inputs and save separate copies. Use preview:true to simulate. ' +
    officeWorkflows.map((t) => t.name).join(', '),
  options: [
    {
      name: 'ops',
      value: 'json',
      description: 'One JSON object with files and workflow options, or - for stdin.',
    },
  ],
  async run(args, ctx) {
    const spec = officeWorkflow(args.positionals[0] ?? '')
    if (!spec || args.positionals.length !== 1)
      throw new CliError(EXIT.usage, 'Select a workflow. ' + workflowCommand.summary)
    const { text } = readOpsInput(args, ctx)
    let input: Record<string, unknown>
    try {
      input = JSON.parse(text.replace(/^\uFEFF/, ''))
    } catch {
      throw new CliError(EXIT.usage, 'Invalid workflow JSON.')
    }
    const scratch = await mkdtemp(join(tmpdir(), 'bdo-workflow-'))
    try {
      const allowed = (file: string, purpose: 'read' | 'write') => {
        try {
          assertAllowed(file, ctx.env, purpose)
          if (purpose === 'write') assertNotOpenInGui(file, ctx.env)
          return true
        } catch {
          return false
        }
      }
      const reply = await runOfficeWorkflow(
        {
          scratch,
          library: join(bigdogofficeUserDataDir(ctx.env), 'office-templates'),
          defaultFolder: () => ctx.cwd,
          allowed: (p) => allowed(p, 'read'),
          canWrite: (p) => allowed(p, 'write'),
          dirty: async (p) => {
            assertNotOpenInGui(p, ctx.env)
            return false
          },
          resolve: async (path, purpose) => {
            if (purpose === 'read') return resolveInput(path, ctx)
            const folder = assertAllowed(resolve(ctx.cwd, path), ctx.env, 'write')
            if (!(await stat(folder)).isDirectory())
              throw Error('Expected an existing output folder.')
            return folder
          },
          transform: async (task, signal) => {
            signal.throwIfAborted()
            return runTools(task)
          },
          progress: ctx.log,
          runner: () => ({
            run: async (argv, options) => {
              options.signal.throwIfAborted()
              if (argv[0] !== 'convert') throw Error('Expected an internal conversion')
              // All intermediate paths are constructed by OfficeJobs under the private scratch folder.
              await convertCommand.run(parseArgs(argv.slice(1)), {
                ...ctx,
                env: { ...ctx.env, ...options.env, GENOFFICE_ALLOWED_WRITE_ROOTS: scratch },
              })
              return { ok: true, json: { status: 'ok' as const } }
            },
          }),
        },
        spec.name,
        input,
      )
      const result = workflowExecution(reply)
      const paths = reply.rows.flatMap((r) => (r.sha256 && r.path ? [r.path] : []))
      if (result.isError)
        throw new CliError(EXIT.conversion, result.summary ?? 'Workflow failed', { ...reply })
      return {
        summary: result.summary ?? spec.name,
        ...(paths.length === 1 ? { outputPath: paths[0] } : {}),
        detail: { ...reply },
      }
    } finally {
      await rm(scratch, { recursive: true, force: true, maxRetries: 2 }).catch(() => {})
    }
  },
}

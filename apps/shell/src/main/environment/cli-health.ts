import { readFile, lstat } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { bundledCliVersionFor } from '../cli-version.mjs'
import { cliSpawnFailure, createCliRunner, type CliRunnerPaths } from '../mcp/cli-runner'

export type CliHealthCode =
  | 'cli_ready'
  | 'cli_missing'
  | 'cli_metadata_invalid'
  | 'cli_start_failed'
  | 'cli_runtime_failed'
  | 'cli_permission_denied'
  | 'cli_timed_out'
  | 'cli_invalid_response'
  | 'cli_version_mismatch'

function failure(code: string | undefined, fallback: CliHealthCode): CliHealthCode {
  if (code === 'permission') return 'cli_permission_denied'
  if (code === 'missing_executable') return 'cli_missing'
  if (code === 'timeout') return 'cli_timed_out'
  return fallback
}

/** The entry point serves precomputed discovery replies. Its --version
 * alone cannot prove that the actual engine can load its dependencies.
 * Never run the optional terminal shim or take a path from the model. */
export async function probeBundledCli(
  layout: CliRunnerPaths,
  packageJson: string,
  packagedAppVersion?: string,
): Promise<CliHealthCode> {
  let expected: string | null
  try {
    const manifest = JSON.parse(await readFile(packageJson, 'utf8'))
    expected = bundledCliVersionFor(manifest?.version, packagedAppVersion)
  } catch (error) {
    return failure(cliSpawnFailure(error), 'cli_metadata_invalid')
  }
  if (!expected) return 'cli_metadata_invalid'
  const engine = join(dirname(layout.entry), 'genoffice.cjs')
  for (const entry of [layout.entry, engine]) {
    const issue = entry === engine ? 'cli_runtime_failed' : 'cli_start_failed'
    try {
      if (!(await lstat(entry)).isFile()) return 'cli_missing'
      const result = await createCliRunner({ ...layout, entry }).run(['--version'], {
        timeoutMs: 10_000,
      })
      if (result.code !== 0) return failure(result.failure, issue)
      const reply = result.json
      if (
        !result.ok ||
        reply?.status !== 'ok' ||
        !('version' in reply) ||
        typeof reply.version !== 'string'
      )
        return 'cli_invalid_response'
      if (reply.version !== expected) return 'cli_version_mismatch'
    } catch (error) {
      return failure(cliSpawnFailure(error), issue)
    }
  }
  return 'cli_ready'
}

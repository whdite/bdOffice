import type { McpLaunch } from './mcp-launch'

export interface McpProbe {
  state: 'ready' | 'start_failed' | 'unexpected_server' | 'missing_tools' | 'timeout'
  tools: number
  version?: string
}

/** Launch only the locally derived server, never a command read from an
 * assistant's config. The SDK performs initialize + initialized before
 * tools/list. Nothing here opens files, runs an agent, or opens an HTTP port. */
export async function probeMcp(
  launch: McpLaunch,
  env: NodeJS.ProcessEnv,
  timeout = 12000,
): Promise<McpProbe> {
  const [{ Client }, { StdioClientTransport }] = await Promise.all([
    import('@modelcontextprotocol/sdk/client/index.js'),
    import('@modelcontextprotocol/sdk/client/stdio.js'),
  ])
  const client = new Client({ name: 'bigdogoffice-setup', version: '1.0.0' })
  const child: Record<string, string> = { ...launch.env, GENOFFICE_AUDIT_LOG: 'off' }
  for (const k of [
    'HOME',
    'USERPROFILE',
    'APPDATA',
    'LOCALAPPDATA',
    'TEMP',
    'TMPDIR',
    'TMP',
    'GENOFFICE_HOME',
    'GENOFFICE_USER_DATA',
    'XDG_CONFIG_HOME',
  ]) {
    if (env[k]) child[k] = env[k]
  }
  const transport = new StdioClientTransport({
    command: launch.command,
    args: launch.args,
    env: child,
    stderr: 'ignore',
    maxBufferSize: 8 * 1024 * 1024,
  })
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), timeout)
  const options = { timeout, signal: controller.signal }
  try {
    await client.connect(transport, options)
    const server = client.getServerVersion()
    if (server?.name !== 'bigdogoffice' || !client.getServerCapabilities()?.tools)
      return { state: 'unexpected_server', tools: 0 }
    const names = new Set<string>()
    let cursor: string | undefined
    for (let i = 0; i < 5; i++) {
      const list = await client.listTools(cursor ? { cursor } : {}, options)
      for (const tool of list.tools) names.add(tool.name)
      cursor = list.nextCursor
      if (!cursor) break
    }
    const complete =
      !cursor && ['info', 'docs_read', 'sheet_read', 'slides_read'].every((name) => names.has(name))
    return {
      state: complete ? 'ready' : 'missing_tools',
      tools: names.size,
      version: server.version,
    }
  } catch {
    return { state: controller.signal.aborted ? 'timeout' : 'start_failed', tools: 0 }
  } finally {
    clearTimeout(timer)
    await client.close().catch(() => {})
    await transport.close().catch(() => {})
  }
}

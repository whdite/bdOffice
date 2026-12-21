import type { AssistantChecks } from '../../shared/assistant-memory'

export interface StartupChecks {
  connectWorkspace(): Promise<boolean>
  readTaskHistory(): void
  modelConfigured(): Promise<boolean>
}

/** Limit first-run latency even if a provider or its local account bridge is unavailable. */
export async function checkPetStartup(source: StartupChecks): Promise<AssistantChecks> {
  let timer: ReturnType<typeof setTimeout> | undefined
  const timeout = new Promise<undefined>((resolve) => {
    timer = setTimeout(() => resolve(undefined), 6000)
  })
  const probe = (run: () => Promise<boolean> | boolean) =>
    Promise.race([
      Promise.resolve()
        .then(run)
        .catch(() => undefined),
      timeout,
    ])
  try {
    const [workspace, tasks, configured] = await Promise.all([
      probe(() => source.connectWorkspace()),
      probe(() => {
        source.readTaskHistory()
        return true
      }),
      probe(() => source.modelConfigured()),
    ])
    return {
      workspace: workspace === true,
      tasks: tasks === true,
      model: configured === undefined ? 'unknown' : configured ? 'configured' : 'missing',
    }
  } finally {
    clearTimeout(timer)
  }
}

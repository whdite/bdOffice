import { spawn } from 'node:child_process'
import { access, mkdir, readFile, rename, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { randomUUID } from 'node:crypto'
import { z } from 'zod'
import { app, ipcMain, shell, type IpcMainInvokeEvent } from 'electron'
import { coordinatorHome } from '@bigdogoffice/office-coordinator/local'
import { CoordinatorLedger } from '@bigdogoffice/office-coordinator/ledger'
import {
  listPanelTasks,
  markMessagesRead,
  messageActivity,
  panelMessages,
} from '@bigdogoffice/office-coordinator/panel-inbox'
import { localCall } from '@bigdogoffice/office-coordinator/ipc'
import { bindingSchema, digest } from '@bigdogoffice/office-coordinator/protocol'
import { COORDINATOR_CHANNEL } from '../shared/coordinator-api'
import { startDelegateMcp, type DelegateDependencies } from './mcp/delegated-tasks'
import { resolveMingleRuntime } from './mingle-runtime'

const delay = (ms: number) => new Promise<void>((done) => setTimeout(done, ms))
export function registerOfficeCoordinator(
  deps: Omit<DelegateDependencies, 'binding'>,
  guard: (event: IpcMainInvokeEvent) => void,
) {
  const home = coordinatorHome(),
    active = join(home, 'enabled'),
    mingleHome = process.env.BIGDOG_MINGLE_HOME ?? join(home, 'mingle')
  const dist = app.isPackaged
    ? join(process.resourcesPath, 'office-coordinator')
    : resolve(app.getAppPath(), '../../packages/office-coordinator/dist')
  const entry = join(dist, 'host.mjs')
  // The detached host can outlive a desktop update. Both versions share the same durable inbox.
  let inbox: CoordinatorLedger | undefined
  const panelLedger = () => (inbox ??= new CoordinatorLedger(join(home, 'coordinator.sqlite')))
  let published = false
  let worker: Promise<() => Promise<void>> | undefined,
    starting: Promise<void> | undefined,
    gatewayStart: Promise<void> | undefined
  const panel = <T>(route: string, body: unknown = {}) =>
    localCall<T>(home, 'host', 'panel', route, body)
  const enabled = () =>
    access(active).then(
      () => true,
      () => false,
    )
  const launch = (path: string, args: string[], extra: NodeJS.ProcessEnv = {}) => {
    const proc = spawn(process.execPath, [path, ...args], {
      env: { ...process.env, BIGDOG_COORDINATOR_HOME: home, ELECTRON_RUN_AS_NODE: '1', ...extra },
      detached: true,
      windowsHide: true,
      stdio: 'ignore',
    })
    proc.on('error', (err) => console.error('[office-coordinator]', err.message))
    proc.unref()
  }
  const publish = async () => {
    if (published) return
    await access(entry)
    await mkdir(home, { recursive: true, mode: 0o700 })
    const dest = join(home, 'installation.json'),
      tmp = dest + '.' + randomUUID()
    await writeFile(tmp, JSON.stringify({ version: 1, entry }), { mode: 0o600 })
    await rename(tmp, dest)
    published = true
  }
  const start = () =>
    (starting ??= (async () => {
      await publish()
      worker ??= startDelegateMcp(home, deps, app.getVersion()).catch((err) => {
        worker = undefined
        throw err
      })
      await worker
      if (await panel('health').catch(() => null)) return
      launch(entry, [])
      for (let i = 0; i < 100; i++) {
        if (await panel('health').catch(() => null)) return
        await delay(100)
      }
      throw Error('Coordinator did not become available.')
    })().finally(() => {
      starting = undefined
    }))
  const openGateway = () =>
    (gatewayStart ??= (async () => {
      const runtime = async () => {
        try {
          const info = JSON.parse(await readFile(join(mingleHome, 'runtime.json'), 'utf8')),
            url = new URL(info.url)
          if (
            url.protocol !== 'http:' ||
            url.hostname !== '127.0.0.1' ||
            url.username ||
            url.password ||
            !url.port ||
            url.pathname !== '/' ||
            typeof info.adminToken !== 'string'
          )
            return
          if (!(await localCall(home, 'gateway', 'gateway', 'catalog', {}).catch(() => null)))
            return
          url.hash = 'token=' + encodeURIComponent(info.adminToken)
          return url.href
        } catch {
          return
        }
      }
      let url = await runtime()
      if (!url) {
        const cli = join(await resolveMingleRuntime(dist, home), 'dist', 'cli', 'main.js')
        launch(cli, ['start', '--no-open', '--port', '0'], {
          MINGLE_HOME: mingleHome,
          BIGDOG_GATEWAY_ENTRY: join(dist, 'gateway.mjs'),
        })
        for (let i = 0; i < 150 && !url; i++) {
          await delay(100)
          url = await runtime()
        }
      }
      if (!url) throw Error('Managed Mingle did not become available.')
      await shell.openExternal(url)
    })().finally(() => {
      gatewayStart = undefined
    }))
  ipcMain.handle(COORDINATOR_CHANNEL, async (event, action: unknown, input: unknown) => {
    guard(event)
    if (action === 'activity') {
      const on = await enabled()
      return {
        enabled: on,
        ...(on ? messageActivity(panelLedger()) : { active: 0, unread: 0, latest: 0 }),
      }
    }
    if (action === 'state') {
      const on = await enabled()
      const rows = on ? await panel<unknown[]>('bindings').catch(() => null) : null
      const project = await deps.runtime().getWorkspace()
      return {
        enabled: on,
        online: rows !== null,
        bindings: rows ?? [],
        project: project ? { id: project.id, name: project.name } : undefined,
      }
    }
    if (action === 'enable') {
      await start()
      panelLedger()
      await writeFile(active, '1\n', { mode: 0o600 })
      return
    }
    if (!(await enabled())) {
      if (action === 'tasks') return []
      throw Error('Coordinator is not enabled.')
    }
    if (action === 'tasks') return listPanelTasks(panelLedger())
    if (action === 'messages') {
      const { jobId, before } = z
        .object({ jobId: z.string().min(1), before: z.number().int().positive().safe().optional() })
        .parse(input)
      return panelMessages(panelLedger(), jobId, before)
    }
    if (action === 'markMessagesRead') {
      const { through, jobId, from } = z
        .object({
          through: z.number().int().positive().safe(),
          jobId: z.string().min(1).optional(),
          from: z.number().int().positive().safe().optional(),
        })
        .parse(input)
      return markMessagesRead(panelLedger(), through, jobId, from)
    }
    await start()
    if (action === 'gateway') return openGateway()
    if (action === 'history') return panel('history', input)
    if (action === 'catalog') return panel('catalog')
    if (action === 'bind') {
      const v = bindingSchema
        .omit({ id: true, projectId: true })
        .extend({ id: z.string().optional() })
        .parse(input)
      const previous = v.id
        ? (await panel<z.infer<typeof bindingSchema>[]>('bindings')).find((b) => b.id === v.id)
        : undefined
      const projectId = previous?.projectId ?? (await deps.runtime().getWorkspace())?.id
      if (!projectId) throw Error('Select the Office project first.')
      if (!previous) {
        const known = await panel<{ tenant: string; connection: string; chat: string }[]>('catalog')
        if (
          !known.some(
            (row) =>
              row.tenant === v.address.tenant &&
              row.connection === v.address.connection &&
              row.chat === v.address.chat,
          )
        )
          throw Error('Unknown Mingle conversation.')
      }
      const destinations = v.destinations ?? previous?.destinations ?? []
      const knownBindings = await panel<z.infer<typeof bindingSchema>[]>('bindings')
      if (
        destinations.some(
          (id) => !knownBindings.some((b) => b.id === id && b.projectId === projectId),
        )
      )
        throw Error('destination_scope_mismatch')
      return panel('bind', {
        ...v,
        projectId,
        destinations,
        id: previous?.id ?? digest([v.address, projectId]),
      })
    }
    if (action === 'control')
      return panel('control', { ...(input as object), actor: 'local-owner' })
    if (action === 'memory' || action === 'memories' || action === 'metrics' || action === 'pilot')
      return panel(action, input)
    throw Error('Unsupported coordinator request.')
  })
  void enabled()
    .then((on) => {
      if (!on) return
      panelLedger()
      return start()
    })
    .catch((e) => console.error('[office-coordinator]', e.message))
  app.once('will-quit', () => {
    inbox?.close()
    void worker?.then((stop) => stop()).catch(() => {})
  })
}

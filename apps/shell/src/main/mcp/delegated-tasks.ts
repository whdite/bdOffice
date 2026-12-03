import { createHmac, randomUUID } from 'node:crypto'
import { mkdir, realpath, rename, stat, writeFile } from 'node:fs/promises'
import { basename, join, relative, resolve, sep } from 'node:path'
import { DatabaseSync } from 'node:sqlite'
import { z } from 'zod'
import { ArtifactStore } from '@bigdogoffice/office-coordinator/artifacts'
import { localCall } from '@bigdogoffice/office-coordinator/ipc'
import { authentic, localToken } from '@bigdogoffice/office-coordinator/local'
import {
  digest,
  id,
  bindingSchema,
  officeSubmitSchema,
  officeQuerySchema,
  officeControlSchema,
  receiptForClient,
  RECEIPT_METRICS_META,
  type OfficeSubmit,
  type OfficeReceipt,
  type OfficeQuery,
  type OfficeControl,
  type Binding,
} from '@bigdogoffice/office-coordinator/protocol'
import type { AssistantTaskService } from '../agent-tasks/service'
import { canonicalizeWorkspacePath, type WorkspaceAgentRuntime } from '../workspace-agent/service'
import { delegatedSave, delegatedTableChecks } from '../workspace-agent/delegated-delivery'
import type { AssistantTaskView } from '../../shared/assistant-task-api'
import { McpServerService, type McpToolDefinition } from './mcp-server'

interface Admission {
  key: string
  binding: string
  session: string
  hash: string
  payload: string
  root: string | null
  stopped: number
  frozen: string | null
  sources: string | null
}
export interface DelegateDependencies {
  tasks(): AssistantTaskService
  runtime(): WorkspaceAgentRuntime
  binding(id: string): Promise<Binding>
}
const retireSchema = z
  .object({ bindingId: id, submitRequestId: id, action: z.literal('retire') })
  .strict()
export class DelegatedOfficeTasks {
  private readonly db: DatabaseSync
  private readonly locks = new Map<string, Promise<unknown>>()
  private readonly blobs: ArtifactStore
  private readonly reviewedVersions = new Map<string, number>()
  constructor(
    private readonly home: string,
    private readonly deps: DelegateDependencies,
    dbPath = join(home, 'office-delegations.sqlite'),
  ) {
    this.db = new DatabaseSync(dbPath)
    this.db.exec(`PRAGMA journal_mode=WAL; PRAGMA synchronous=FULL; PRAGMA busy_timeout=5000;
      CREATE TABLE IF NOT EXISTS admissions(key TEXT PRIMARY KEY,binding TEXT NOT NULL,session TEXT NOT NULL,hash TEXT NOT NULL,payload TEXT NOT NULL,root TEXT,stopped INTEGER NOT NULL DEFAULT 0,frozen TEXT);
      CREATE TABLE IF NOT EXISTS controls(id TEXT PRIMARY KEY,digest TEXT NOT NULL,receipt TEXT);
      CREATE TABLE IF NOT EXISTS retirements(key TEXT PRIMARY KEY,binding TEXT NOT NULL);`)
    this.blobs = new ArtifactStore(join(home, 'artifacts'))
    if (
      !this.db
        .prepare('PRAGMA table_info(admissions)')
        .all()
        .some((r) => r.name === 'sources')
    )
      this.db.exec('ALTER TABLE admissions ADD COLUMN sources TEXT')
  }
  close() {
    this.db.close()
  }
  private async serial<T>(key: string, fn: () => Promise<T>) {
    const prev = this.locks.get(key) ?? Promise.resolve()
    const next = prev.catch(() => {}).then(fn)
    this.locks.set(key, next)
    try {
      return await next
    } finally {
      if (this.locks.get(key) === next) this.locks.delete(key)
    }
  }
  private lookup(key: string): Admission | undefined {
    return this.db.prepare('SELECT * FROM admissions WHERE key=?').get(key) as unknown as
      Admission | undefined
  }
  private key(binding: string, request: string) {
    return digest(['office-coordinator-v1', binding, request])
  }
  private owned(taskId: string, binding: string) {
    const tasks = this.deps.tasks(),
      task = tasks.store.get(taskId),
      req = tasks.store.request(taskId)
    const a = this.lookup(req.requestId)
    if (!a || a.binding !== binding || a.session !== task.sessionId) throw Error('scope_mismatch')
    return { a, task }
  }
  private async snapshot(
    a: Admission,
    task: AssistantTaskView,
    cursor?: number,
    checkCurrent = false,
  ): Promise<OfficeReceipt> {
    const store = this.deps.tasks().store
    const req = officeSubmitSchema.parse(JSON.parse(a.payload))
    if (
      task.state === 'interrupted' &&
      task.reason === 'outcome_unknown' &&
      this.reviewedVersions.get(task.id) !== task.revision
    ) {
      task = await this.deps.tasks().refreshInterruptedTask(task.id)
      if (task.state === 'interrupted') this.reviewedVersions.set(task.id, task.revision)
    }
    if (task.state !== 'interrupted') this.reviewedVersions.delete(task.id)
    const artifacts: OfficeReceipt['artifacts'] = a.frozen ? JSON.parse(a.frozen) : []
    if (
      !a.frozen &&
      a.root &&
      ['completed', 'cancelled', 'failed', 'paused', 'interrupted'].includes(task.state)
    ) {
      const root = a.root
      const saved = store.saveTargets(task.id)
      for (const name of req.plan.outputs) {
        const witness = delegatedSave(root, name, saved)
        if (!witness?.diskDigest) continue
        const snapshot = await this.blobs
          .savedVersion(a.binding, root, name, witness.diskDigest)
          .catch((error) => {
            if (
              error.code === 'ENOENT' ||
              ['artifact_mismatch', 'artifact_length_mismatch'].includes(error.message)
            )
              return undefined
            throw error
          })
        if (!snapshot) continue
        const { ref } = snapshot
        artifacts.push({
          ...ref,
          evidence: digest([task.id, witness.fileIdentity, name, witness.diskDigest]),
        })
      }
      if (artifacts.length === req.plan.outputs.length && task.state === 'completed')
        this.db
          .prepare('UPDATE admissions SET frozen=? WHERE key=? AND frozen IS NULL')
          .run(JSON.stringify(artifacts), a.key)
    }
    const messages = task.state === 'completed' ? (store.restore(task.id)?.messages ?? []) : []
    const last = [...messages].reverse().find((m) => m.role === 'assistant' && m.text.trim())
    const names = req.plan.outputs.filter((name) =>
      task.reviewTargets?.some((path) => basename(path) === name),
    )
    const confirmation =
      task.confirmation ??
      (task.state === 'interrupted' && task.reviewTargets
        ? {
            id: digest([task.id, task.revision, 'effect-review']),
            kind: 'conflict' as const,
            text:
              '办公端已回读现有证据，仍需核对' +
              (names.length ? '「' + names.join('、') + '」' : '本次委托涉及的文件') +
              '。请检查该步骤的结果并在此回复「已核对」。',
          }
        : undefined)
    const permissions =
      confirmation?.kind === 'approval'
        ? this.deps.runtime().taskPermissions(a.session, task.id, true)
        : []
    const observed: NonNullable<OfficeReceipt['observed']> = []
    if (checkCurrent && a.root) {
      for (const ref of artifacts) {
        const path = join(a.root, ref.name)
        const observation = await this.deps
          .runtime()
          .observeAssistantTarget(a.session, path, this.deps.tasks().bootId)
        const v = observation.version
        if (!v.exists || !v.complete || !v.diskDigest)
          observed.push({ name: ref.name, state: 'missing' })
        else if (v.dirty) observed.push({ name: ref.name, state: 'dirty' })
        else if (v.diskDigest === ref.sha256) observed.push({ name: ref.name, state: 'same' })
        else
          observed.push({
            name: ref.name,
            state: 'changed',
            artifact: await this.blobs.freeze(
              a.binding,
              path,
              { bytes: (await stat(path)).size, sha256: v.diskDigest },
              ref.name,
            ),
          })
      }
    }
    let effects: OfficeReceipt['effects']
    if (
      ['completed', 'cancelled', 'failed', 'paused', 'interrupted', 'waiting_user'].includes(
        task.state,
      )
    ) {
      try {
        effects = store.effectCounts(task.id)
      } catch {
        /* The native task receipt is available independently of optional statistics. */
      }
    }
    return {
      taskId: task.id,
      briefRevision: req.briefRevision,
      revision: task.revision,
      state: task.state,
      modelTurns: task.budget.usedModelTurns,
      activeMs: task.budget.usedActiveMs,
      ...(effects ? { effects } : {}),
      artifacts,
      ...(checkCurrent ? { observed } : {}),
      ...store.taskUpdates(task.id, cursor),
      ...(last?.role === 'assistant' ? { answer: last.text.slice(0, 32_000) } : {}),
      ...(task.reason ? { reason: task.reason } : {}),
      ...(confirmation
        ? {
            decision: {
              id: confirmation.id,
              kind: confirmation.kind,
              text: confirmation.text,
              ...(permissions.length === 1 && permissions[0].allowRound
                ? { allowRound: true }
                : {}),
            },
          }
        : {}),
    }
  }
  async submit(raw: OfficeSubmit) {
    const r = officeSubmitSchema.parse(raw),
      key = this.key(r.bindingId, r.requestId)
    return this.serial(key, async () => {
      const binding = await this.deps.binding(r.bindingId)
      if (binding.id !== r.bindingId) throw Error('scope_mismatch')
      const tasks = this.deps.tasks(),
        runtime = this.deps.runtime(),
        hash = digest(r)
      let a = this.lookup(key)
      if (a && a.hash !== hash) throw Error('request_conflict')
      const old = tasks.store.receiptForRequest(key)
      if (a && old) return { ...(await this.snapshot(a, old.task)), duplicate: true }
      if (this.db.prepare('SELECT 1 FROM retirements WHERE key=?').get(key))
        throw Error('office_request_retired')
      if (!a) {
        this.db
          .prepare('INSERT INTO admissions(key,binding,session,hash,payload) VALUES(?,?,?,?,?)')
          .run(key, r.bindingId, randomUUID(), hash, JSON.stringify(r))
        a = this.lookup(key)!
      }
      const project = await realpath(await runtime.workspaceRoot(binding.projectId))
      let material: OfficeSubmit['inputs']
      if (a.sources) material = JSON.parse(a.sources)
      else {
        material = [...r.inputs]
        for (const hint of r.plan.projectFiles ?? []) {
          const source = await canonicalizeWorkspacePath(project, hint)
          if (relative(resolve(project, hint), source)) throw Error('input_scope_mismatch')
          material.push(
            await this.blobs.freeze(binding.id, source).catch((error) => {
              if (error.code === 'ENOENT') throw Error('input_missing: ' + hint)
              throw error
            }),
          )
        }
        this.db
          .prepare('UPDATE admissions SET sources=? WHERE key=?')
          .run(JSON.stringify(material), key)
      }
      const folder = join(
        project,
        '大狗委托',
        digest(binding.id).slice(0, 16),
        digest(r.parentTaskId).slice(0, 20),
        'v' + r.briefRevision + '-' + key.slice(0, 12),
      )
      let dir = project
      for (const segment of relative(project, folder).split(sep)) {
        dir = join(dir, segment)
        await mkdir(dir, { recursive: true, mode: 0o700 })
        if (relative(project, await realpath(dir)) !== relative(project, dir))
          throw Error('workspace_scope_mismatch')
      }
      this.db.prepare('UPDATE admissions SET root=? WHERE key=?').run(folder, key)
      a.root = folder
      const inputs: string[] = []
      const inputsDir = join(folder, 'inputs')
      await mkdir(inputsDir, { recursive: true, mode: 0o700 })
      if ((await realpath(inputsDir)) !== inputsDir) throw Error('input_scope_mismatch')
      for (const [i, file] of material.entries()) {
        const alias = 'inputs/' + (i + 1) + '-' + file.name
        await this.blobs.materialize(binding.id, file, join(folder, alias))
        inputs.push(alias)
      }
      if (r.briefArtifact) {
        const alias = 'inputs/' + r.briefArtifact.name
        await this.blobs.materialize(binding.id, r.briefArtifact, join(folder, alias))
        inputs.push(alias)
      }
      for (const name of r.plan.outputs) {
        const destination = join(folder, name)
        const existing = await realpath(destination).catch((err) => {
          if (err.code === 'ENOENT') return null
          throw err
        })
        if (existing && existing !== destination) throw Error('output_scope_mismatch')
        const template = r.plan.templates?.[name]
        const candidates = template
          ? material.filter((f) => f.name === template || f.sha256 === template)
          : []
        const previous = [...material].reverse().find((f) => f.name === name)
        if (!previous && new Set(candidates.map((x) => x.sha256)).size > 1)
          throw Error('ambiguous_input_template')
        const source = previous ?? candidates[0]
        if (template && !source) throw Error('input_template_missing')
        if (source) await this.blobs.materialize(binding.id, source, join(folder, name))
      }
      const ws = await runtime.delegatedWorkspace(folder, binding.projectId)
      const session = await runtime.createSession(ws.id, {
        reservedId: a.session,
        title: r.plan.goal.slice(0, 100),
        delegated: {
          bindingId: r.bindingId,
          artifactHome: this.home,
          parentTaskId: r.parentTaskId,
          projectId: binding.projectId,
          inputs,
          outputs: r.plan.outputs,
          tableChecks: delegatedTableChecks({ ...r, inputs: material }, inputs),
        },
      })
      const input = {
        text: r.brief ?? r.plan.goal,
        instructions: [
          r.plan.goal,
          '验收要求',
          ...r.plan.criteria,
          '已暂存的输入文件',
          ...inputs,
          '可写输出文件',
          ...r.plan.outputs,
          '有模板的输出已从输入复制。先检查输出副本，在副本上编辑，保存并回读。按本轮要求验收后提交办公结果。',
        ].join('\n'),
        requestId: key,
        requiredResult: r.plan.result,
      }
      // Explicit new work. A different task's pending clarification never consumes this request.
      const result = tasks.submit({
        requestId: key,
        sessionId: session.id,
        entry: 'workspace',
        input,
        requiredResult: r.plan.result,
      })
      return { ...(await this.snapshot(a, result.task)), duplicate: result.duplicate }
    })
  }
  async get(raw: OfficeQuery) {
    const q = officeQuerySchema.parse(raw)
    await this.deps.binding(q.bindingId)
    if (q.taskId) {
      const { a, task } = this.owned(q.taskId, q.bindingId)
      return this.snapshot(a, task, q.afterCursor, q.checkCurrent)
    }
    const key = this.key(q.bindingId, q.requestId!),
      a = this.lookup(key),
      r = this.deps.tasks().store.receiptForRequest(key)
    return a && r ? this.snapshot(a, r.task, q.afterCursor, q.checkCurrent) : null
  }
  async retire(binding: string, request: string) {
    const key = this.key(binding, request)
    return this.serial(key, async () => {
      await this.deps.binding(binding)
      this.db.prepare('INSERT OR IGNORE INTO retirements VALUES(?,?)').run(key, binding)
      const a = this.lookup(key),
        tasks = this.deps.tasks(),
        r = tasks.store.receiptForRequest(key)
      if (!a || !r) return null
      const t = r.task
      const stopped =
        ['completed', 'cancelled', 'failed'].includes(t.state) || t.pendingControl === 'cancel'
      const result = stopped
        ? t
        : await tasks.control({
            taskId: t.id,
            action: 'cancel',
            expectedRevision: t.revision,
            requestId: digest(['retire', key, t.revision]),
          })
      return this.snapshot(a, result)
    })
  }
  async control(raw: OfficeControl) {
    const c = officeControlSchema.parse(raw)
    await this.deps.binding(c.bindingId)
    const owner = this.owned(c.taskId, c.bindingId)
    return this.serial(owner.a.key, async () => {
      const { a, task } = this.owned(c.taskId, c.bindingId),
        tasks = this.deps.tasks(),
        rt = this.deps.runtime()
      const key = this.key(c.bindingId, c.requestId),
        hash = digest(c)
      const old = this.db.prepare('SELECT * FROM controls WHERE id=?').get(key)
      if (old && old.digest !== hash) throw Error('request_conflict')
      if (old?.receipt) return receiptFrom(String(old.receipt))
      if (!old) this.db.prepare('INSERT INTO controls VALUES(?,?,NULL)').run(key, hash)
      if (
        task.revision !== c.expectedRevision ||
        (c.action === 'reconcile' &&
          c.decisionId !==
            (task.confirmation?.id ?? digest([task.id, task.revision, 'effect-review'])))
      ) {
        const result = { ...(await this.snapshot(a, task)), controlStatus: 'superseded' as const }
        this.db.prepare('UPDATE controls SET receipt=? WHERE id=?').run(JSON.stringify(result), key)
        return result
      }
      if (c.action === 'answer') {
        const r = tasks.answer(
          {
            requestId: key,
            taskId: task.id,
            confirmationId: c.decisionId!,
            expectedRevision: c.expectedRevision,
            answer: c.answer!,
          },
          false,
        )
        if (!r.duplicate) await rt.recordTaskReply(a.session, c.answer!)
        tasks.start()
      } else if (c.action === 'allow' || c.action === 'deny') {
        if (
          task.confirmation?.id === c.decisionId &&
          task.confirmation?.kind === 'approval' &&
          task.revision === c.expectedRevision
        ) {
          const permissions = rt.taskPermissions(a.session, task.id)
          if (permissions.length !== 1) throw Error('STALE_TASK_APPROVAL')
          rt.resolveTaskPermission(
            a.session,
            task.id,
            permissions[0].id,
            c.action === 'allow',
            c.allowRound,
          )
        } else if (!old) throw Error('STALE_TASK_APPROVAL')
      } else {
        await tasks.control({
          taskId: task.id,
          requestId: key,
          expectedRevision: c.expectedRevision,
          action: c.action,
          ...(c.action === 'reconcile'
            ? { reviewed: true, continueAfterReview: c.continueAfterReview ?? true }
            : {}),
        })
      }
      const result = {
        ...(await this.snapshot(a, tasks.store.get(task.id))),
        controlStatus: 'applied' as const,
      }
      this.db.prepare('UPDATE controls SET receipt=? WHERE id=?').run(JSON.stringify(result), key)
      return result
    })
  }
  tools(): McpToolDefinition[] {
    return [
      {
        name: 'office_task_submit',
        description: 'Accept a scoped Office job and return its durable receipt.',
        inputSchema: officeSubmitSchema.shape,
        handler: async (a, meta) =>
          receiptForClient(
            await this.submit(officeSubmitSchema.parse(a)),
            meta?.[RECEIPT_METRICS_META] === true,
          ),
      },
      {
        name: 'office_task_get',
        description: 'Read one job, cursor and verified file references.',
        inputSchema: officeQuerySchema.shape,
        handler: async (a, meta) =>
          receiptForClient(
            await this.get(officeQuerySchema.parse(a)),
            meta?.[RECEIPT_METRICS_META] === true,
          ),
      },
      {
        name: 'office_task_control',
        description: 'Control the specified task or decision, or fence a superseded admission.',
        inputSchema: {
          ...officeControlSchema.shape,
          taskId: id.optional(),
          requestId: id.optional(),
          expectedRevision: officeControlSchema.shape.expectedRevision.optional(),
          action: z.enum([
            'pause',
            'resume',
            'cancel',
            'retry',
            'answer',
            'allow',
            'deny',
            'reconcile',
            'retire',
          ]),
          submitRequestId: id.optional(),
        },
        handler: async (a, meta) =>
          receiptForClient(
            await (a.action === 'retire'
              ? this.retireChecked(a)
              : this.control(officeControlSchema.parse(a))),
            meta?.[RECEIPT_METRICS_META] === true,
          ),
      },
    ]
  }
  private retireChecked(input: unknown) {
    const c = retireSchema.parse(input)
    return this.retire(c.bindingId, c.submitRequestId)
  }
}
function receiptFrom(text: string): OfficeReceipt {
  return JSON.parse(text) as OfficeReceipt
}

export async function startDelegateMcp(
  home: string,
  deps: Omit<DelegateDependencies, 'binding'>,
  version: string,
) {
  const instance = randomUUID()
  const token = createHmac('sha256', await localToken(home, 'office'))
    .update(instance)
    .digest('hex')
  const worker = new DelegatedOfficeTasks(home, {
    ...deps,
    binding: async (bindingId) =>
      bindingSchema.parse(await localCall(home, 'host', 'office', 'binding', { bindingId })),
  })
  const server = new McpServerService({
    port: 0,
    version,
    authenticate: (req) => authentic(req.headers.authorization, token),
    tools: worker.tools(),
  })
  try {
    await server.start()
    const dest = join(home, 'office-endpoint.json'),
      tmp = dest + '.' + randomUUID()
    await writeFile(tmp, JSON.stringify({ port: server.getPort(), instance }), { mode: 0o600 })
    await rename(tmp, dest)
    return async () => {
      await server.stop()
      worker.close()
    }
  } catch (e) {
    await server.stop()
    worker.close()
    throw e
  }
}

import { describe, it, expect, vi } from 'vitest'
import { mkdtemp, mkdir, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { createHash } from 'node:crypto'
import { ManagedSessionStore } from '@genoffice/project-store'
import { WorkspaceAgentRuntime } from '../src/main/workspace-agent/service'
import { AssistantTaskService } from '../src/main/agent-tasks/service'
import { TaskStore } from '../src/main/agent-tasks/store'
import { LocalFileAccessPolicy } from '../src/main/document-context/file-access-policy'
import { submitAssistantMessage } from '../src/main/mobile-host/submit'
import { explorerActions } from '../src/shared/explorer'
import { taskInput, type NoticeUpdate } from '../src/main/explorer/commands'
import { observeExplorerTask } from '../src/main/explorer/tasks'

describe.skipIf(process.platform !== 'win32')('Explorer through the desktop scheduler', () => {
  it.each(['auto', 'per-action'] as const)(
    'tracks a real saved copy, including fast completion and %s approvals',
    async (mode) => {
      const root = await realpath(await mkdtemp(join(tmpdir(), 'bdo-explorer-task-')))
      const work = join(root, 'work'),
        output = join(root, 'out')
      await mkdir(work)
      await mkdir(output)
      const file = join(work, 'input.md'),
        saved = join(output, '摘要.docx')
      await writeFile(file, '# 项目\n12月提交')
      const policy = new LocalFileAccessPolicy({
        protectedRoots: [root],
        ownedOutputRoots: () => [work, output],
      })
      const store = new ManagedSessionStore(root)
      const ledger = new TaskStore(':memory:')
      let turn = 0
      const exposed: string[][] = []
      const runtime = new WorkspaceAgentRuntime({
        userDataPath: root,
        managedSessions: store,
        toolProfile: 'p1',
        readLanguage: () => 'zh-CN',
        approvalMode: () => mode,
        resolveUserPath: (p, cwd) => policy.resolve(p, cwd),
        defaultOutputDirectory: () => work,
        transport: {
          stream(req, cb) {
            exposed.push((req.tools ?? []).map((t) => t.name))
            const i = turn++
            queueMicrotask(() => {
              if (i === 0) cb.onToolCall({ id: 'read', name: 'md.read', input: { path: file } })
              else if (i === 1)
                cb.onToolCall({
                  id: 'create',
                  name: 'docx.create',
                  input: {
                    path: saved,
                    title: '摘要',
                    paragraphs: [{ role: 'body', text: '12月提交。' }],
                  },
                })
              else cb.onDelta('已生成并保存摘要。')
              cb.onDone()
            })
            return {
              cancel() {
                cb.onDone()
              },
            }
          },
        },
      })
      const workspace = await runtime.setManagedProject('default', { activate: false })
      const session = await runtime.createSession(workspace.id, { title: 'AI 总结文档 · input.md' })
      const tasks: AssistantTaskService = new AssistantTaskService(ledger.assistant, {
        isActiveSession: (id) => store.info(id).state === 'active',
        providerRevision: () => 'test',
        workspace: (r, t) =>
          runtime.bindAssistantTask(r, t, tasks.bootId, ledger.assistant.plan(t.id).lastTargets),
        saveReview: (sid, review) => runtime.saveTaskReview(sid, review),
      })
      const events: NoticeUpdate[] = []
      const off = await runtime.subscribeReady(session.id, (event) => {
        if (event.type === 'permission.requested')
          setTimeout(
            () => void runtime.resolvePermission(session.id, event.permission!.id, 'allow-once'),
            45,
          )
      })
      let stop: (() => void) | undefined
      try {
        const input = taskInput(
          explorerActions.find((a) => a.id === 'summary')!,
          [file],
          output,
          true,
        )
        const receipt = await submitAssistantMessage(
          tasks,
          runtime,
          session.id,
          input,
          false,
          undefined,
          true,
        )
        stop = observeExplorerTask(ledger.assistant, receipt.taskId, true, (n) => events.push(n))
        await vi.waitFor(
          () => expect(events.some((n) => n.state === 'ready' || n.state === 'error')).toBe(true),
          { timeout: 8000, interval: 35 },
        )
        const record = tasks.store.get(receipt.taskId)
        expect(record).toMatchObject({ sessionId: session.id, state: 'completed' })
        expect(exposed[0]).toContain('docx.create')
        expect(exposed[0]).not.toContain('docx.edit')
        expect(await readFile(file, 'utf8')).toBe('# 项目\n12月提交')
        const digest = createHash('sha256')
          .update(await readFile(saved))
          .digest('hex')
        expect(events.at(-1)).toMatchObject({ state: 'ready', files: [{ path: saved, digest }] })
        if (mode === 'per-action') expect(events.some((n) => n.state === 'attention')).toBe(true)
        const late: NoticeUpdate[] = []
        observeExplorerTask(ledger.assistant, receipt.taskId, true, (n) => late.push(n))()
        expect(late.at(-1)).toEqual(events.at(-1))
      } finally {
        stop?.()
        off()
        tasks.close()
        ledger.close()
        await rm(root, { recursive: true, force: true, maxRetries: 6 })
      }
    },
  )
})

import { dirname, relative } from 'node:path'
import type { AssistantTaskService } from '../agent-tasks/service'
import type { NoticeUpdate } from './commands'
import { localExplorerPath } from './registry'

type Store = Pick<
  AssistantTaskService['store'],
  'assertVisible' | 'get' | 'request' | 'saveTargets' | 'onTaskChanged'
>

/** Subscribe first, then project the current revision, including jobs that finished before subscribe. */
export function observeExplorerTask(
  store: Store,
  id: string,
  zh: boolean,
  update: (notice: NoticeUpdate, terminal: boolean) => void,
) {
  const t = (cn: string, en: string) => (zh ? cn : en)
  let last = -1
  let scheduled = false
  let active = true
  const off = store.onTaskChanged((changed) => {
    if (changed !== id || scheduled || !active) return
    scheduled = true
    queueMicrotask(() => {
      scheduled = false
      if (active) read()
    })
  })
  function close() {
    if (active) off()
    active = false
  }
  function read() {
    try {
      store.assertVisible(id)
      const task = store.get(id)
      if (last === task.revision) return
      last = task.revision
      const state = task.state
      if (state === 'completed' || state === 'failed' || state === 'cancelled') {
        close()
        const input = store.request(id).input
        const folder = input.explorerOutput
        const files = store
          .saveTargets(id)
          .flatMap(({ saved }) =>
            folder &&
            saved?.diskDigest &&
            localExplorerPath(saved.path) &&
            !relative(dirname(saved.path), folder) &&
            !input.references?.some((ref) => ref.path && !relative(ref.path, saved.path))
              ? [{ path: saved.path, digest: saved.diskDigest }]
              : [],
          )
        const missing =
          state === 'completed' && input.requiredResult === 'saved_artifact' && !files.length
        const text =
          state === 'cancelled'
            ? t('任务已取消', 'Task cancelled')
            : state === 'failed'
              ? t('任务未完成，请查看工作记录。', 'Task failed. See the work record.')
              : missing
                ? t('未找到保存回执，请在任务中核对。', 'No verified output. Review the task.')
                : files.length
                  ? t('已保存 ' + files.length + ' 份文件', 'Saved ' + files.length + ' file(s)')
                  : t('结果已保存到工作记录。', 'Answer saved in work records.')
        update(
          {
            state: state !== 'completed' ? 'error' : missing ? 'attention' : 'ready',
            text,
            files,
            task: id,
          },
          true,
        )
        return
      }
      const paused = [
        'waiting_user',
        'interrupted',
        'paused',
        'waiting_device',
        'waiting_resource',
      ].includes(state)
      update(
        {
          state: paused ? 'attention' : 'working',
          text: paused
            ? t(
                '任务正在等待，打开原会话查看并继续。',
                'This task is waiting. Open it to continue.',
              )
            : state === 'verifying'
              ? t('正在核对结果…', 'Verifying results…')
              : t('已加入工作记录，正在处理…', 'In work records · processing…'),
          task: id,
        },
        false,
      )
    } catch {
      close()
      update(
        { state: 'error', text: t('当前无法访问这条工作记录。', 'Work record unavailable.') },
        true,
      )
    }
  }
  read()
  return close
}

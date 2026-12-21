import type { PetNoticeKind, PetPose, PetSnapshot, PetTask } from '../../../shared/desktop-pet-api'
import { TASK_TERMINAL_STATES } from '../../../shared/assistant-task-api'

export function isActive(task?: PetTask): boolean {
  return !!task && !TASK_TERMINAL_STATES.has(task.state)
}
export function statusLabel(state: PetSnapshot, zh: boolean): string {
  if (state.unavailable) return zh ? '工作区暂不可用' : 'Workspace unavailable'
  const t = state.task
  if (!t) return zh ? '随时待命' : 'Ready'
  switch (t.state) {
    case 'queued':
      return zh ? '已加入队列' : 'Queued'
    case 'waiting_device':
      return zh ? '等待编辑器' : 'Waiting for the editor'
    case 'waiting_resource':
      return zh ? '正在排队' : 'Waiting for a resource'
    case 'preparing':
      return zh ? '准备中' : 'Preparing'
    case 'running':
      return state.pose === 'read'
        ? zh
          ? '正在查阅'
          : 'Reading'
        : state.pose === 'write'
          ? zh
            ? '正在处理文件'
            : 'Working on a file'
          : zh
            ? '思考中'
            : 'Thinking'
    case 'verifying':
      return zh ? '正在核对' : 'Checking results'
    case 'waiting_user':
      return t.waitingFor === 'clarification' || t.question
        ? zh
          ? '需要你补充'
          : 'Question for you'
        : t.waitingFor === 'approval' || t.permission
          ? zh
            ? '需要你确认'
            : 'Approval needed'
          : zh
            ? '等待确认'
            : 'Waiting for you'
    case 'paused':
      return zh ? '已暂停' : 'Paused'
    case 'pausing':
      return zh ? '正在暂停' : 'Pausing'
    case 'cancelling':
      return zh ? '正在停止' : 'Stopping'
    case 'cancelled':
      return zh ? '已停止' : 'Stopped'
    case 'completed':
      return t.pending
        ? zh
          ? '有文件待核对'
          : 'Review needed'
        : t.savedCount || t.saved.length
          ? zh
            ? '已保存并核对'
            : 'Saved and checked'
          : zh
            ? '已完成'
            : 'Done'
    case 'failed':
      return zh ? '任务未完成' : 'Could not complete'
    case 'interrupted':
      return zh ? '请核对任务' : 'Review this task'
  }
}

export function noticeLabel(kind: PetNoticeKind, zh: boolean, work?: PetPose) {
  switch (kind) {
    case 'working':
      if (work === 'think') return zh ? 'Office 正在思考' : 'Office is thinking'
      if (work === 'read') return zh ? 'Office 正在查阅' : 'Office is reading'
      if (work === 'write') return zh ? 'Office 正在处理文件' : 'Office is editing'
      if (work === 'verify') return zh ? 'Office 正在核对' : 'Office is checking'
      if (work === 'pause') return zh ? 'Office 已暂停' : 'Office paused'
      return zh ? '大狗正在忙' : 'Office is working'
    case 'reminder':
      return zh ? '待办提醒到了' : 'A reminder is due'
    case 'bot':
      return zh ? 'Bot 有新消息' : 'New Bot message'
    case 'message':
      return zh ? 'Office 有新回复' : 'New Office reply'
    case 'task':
      return zh ? '有任务完成了' : 'A task is done'
    case 'blocked':
      return zh ? '有任务需要核对' : 'A task needs review'
    case 'attention':
      return zh ? '有任务等你确认' : 'A task needs you'
    case 'reply':
      return zh ? 'Office 等你回复' : 'Office needs a reply'
  }
}

type PetInteraction = {
  dragging: boolean
  landing: boolean
  fileHover: boolean
  greeting: boolean
  hover: boolean
  sleeping: boolean
  recent: boolean
  typing: boolean
  unread: boolean
  sending: boolean
}

const alertPoses: Record<PetNoticeKind, PetPose> = {
  working: 'write',
  bot: 'message',
  message: 'message',
  reminder: 'remind',
  task: 'done',
  attention: 'wait',
  reply: 'reply',
  blocked: 'error',
}

/** One priority order drives both the drawing and its action. */
export function petSignal(
  state: PetSnapshot,
  ui: PetInteraction,
  zh: boolean,
): {
  pose: PetPose
  caption?: string
  notice?: string
} {
  const t = state.task,
    alert = state.notice,
    open = !!state.layout.panel
  const status = statusLabel(state, zh)
  if (ui.dragging) return { pose: 'drag' }
  if (ui.fileHover)
    return {
      pose: 'carry',
      caption: isActive(t)
        ? zh
          ? '另开任务处理'
          : 'Use in a new task'
        : zh
          ? '松开添加文件'
          : 'Drop to attach',
    }
  if (t?.state === 'waiting_user') return { pose: state.pose, caption: status }
  if (state.unavailable) return { pose: 'error', caption: status }
  if (ui.landing) return { pose: 'land' }
  const actionable = alert && ['reply', 'attention', 'blocked'].includes(alert.kind)
  if (
    !open &&
    alert &&
    (actionable || (!isActive(t) && !(ui.recent && t?.state === 'completed')))
  ) {
    return {
      pose: alert.work ?? alertPoses[alert.kind],
      caption: noticeLabel(alert.kind, zh, alert.work),
      notice: alert.id,
    }
  }
  if (
    ui.sending &&
    (!t ||
      t.state === 'queued' ||
      t.state === 'preparing' ||
      (t.state === 'running' && state.pose === 'think'))
  )
    return { pose: 'send', caption: zh ? '收到指令' : 'Command received' }
  if (open && ui.typing && !isActive(t)) return { pose: 'listen' }
  if (isActive(t)) return { pose: state.pose, caption: status }
  if (ui.recent && t)
    return {
      pose: state.pose,
      caption:
        t.pending || t.state !== 'completed' || t.savedCount
          ? status
          : zh
            ? '有新回复'
            : 'Reply ready',
    }
  if (!open && ui.unread)
    return {
      pose: 'message',
      caption: t?.savedCount
        ? zh
          ? '文件已就绪'
          : 'Files ready'
        : zh
          ? '有新回复'
          : 'Reply ready',
    }
  if (open) return { pose: ui.typing ? 'listen' : 'idle' }
  if (ui.hover || ui.greeting) return { pose: 'wave', caption: zh ? '点我下指令' : 'Quick command' }
  return { pose: ui.sleeping ? 'sleep' : 'idle' }
}

export function petError(error: unknown, zh: boolean) {
  const message = String(error)
  const hints: Record<string, [string, string]> = {
    pet_no_document: ['请先打开一份 Office 文档。', 'Open an Office document first.'],
    pet_no_selection: [
      '请先选中文字或单元格，也可以直接把文字拖过来。',
      'Select text or cells first, or drag text here.',
    ],
    pet_source_changed: ['原件或选区有变动，请重新引用。', 'The source changed. Attach it again.'],
    pet_stale_suggestion: ['这条建议已过期。', 'This suggestion is out of date.'],
    pet_empty_source: ['没有可用文字。', 'No text available.'],
    pet_material_limit: [
      '一次最多引用 8,000 个字符，请缩小选区或添加文件。',
      'Use up to 8,000 characters or attach a file.',
    ],
    pet_voice_limit: ['听写内容过长，请分段输入。', 'Dictate a shorter command.'],
    pet_voice_timeout: ['听写已超时，请重试。', 'Dictation timed out. Try again.'],
    pet_no_voice: ['没有听清，请再说一次。', 'No speech recognized. Try again.'],
    pet_no_speech: [
      '请检查 Windows 离线语音识别语言包。',
      'Check the Windows offline speech language pack.',
    ],
    pet_microphone: [
      '听写不可用，请检查麦克风和系统语音组件。',
      'Check your microphone and system speech components.',
    ],
    pet_separate_files: [
      '有独立任务的附件待处理。',
      'There are pending files for a separate task.',
    ],
  }
  for (const [key, value] of Object.entries(hints))
    if (message.includes(key)) return value[zh ? 0 : 1]
  if (/pet_stale_file/.test(message))
    return zh ? '文件已变化，请回到完整对话核对。' : 'The file changed. Review it in the full chat.'
  if (/pet_context_changed|task_context_changed|task_session_inactive/.test(message))
    return zh ? '工作区或会话已切换，请核对后再发送。' : 'Check the new workspace before sending.'
  if (/pet_stale|STALE_TASK|stale_revision|permission request/.test(message))
    return zh ? '任务状态已变化，请查看最新进度。' : 'This task changed. Check its latest status.'
  if (/pet_busy|session_busy|SESSION_BUSY/.test(message))
    return zh ? '还在处理上一项任务。' : 'Finishing the previous task.'
  if (
    /pet_file_limit|pet_invalid_file|exceed|ENOENT|EACCES|denied|file.*unavailable/i.test(message)
  )
    return zh
      ? '请使用可读取的本地文件，每个会话最多 16 个。'
      : 'Choose up to 16 readable local files.'
  if (/pet_no_workspace/.test(message))
    return zh ? '请先在大狗 Office 中选择工作区。' : 'Choose a workspace in BigDog Office.'
  if (/api.?key|provider|model|configured|模型|API 密钥/i.test(message))
    return zh ? '请在大狗 Office 中检查模型连接。' : 'Check your model connection in BigDog Office.'
  return zh ? '操作未完成，请打开完整对话查看。' : 'Open the full chat to check what happened.'
}

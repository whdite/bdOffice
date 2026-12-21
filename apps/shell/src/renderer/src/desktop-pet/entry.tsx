import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type CSSProperties,
  type PointerEvent as ReactPointerEvent,
} from 'react'
import { createRoot } from 'react-dom/client'
import {
  Add16Regular,
  Alert16Regular,
  ArrowUp20Filled,
  Attach20Regular,
  Bot20Regular,
  ClipboardPaste16Regular,
  SelectAllOn16Regular,
  Mic20Regular,
  Document16Regular,
  Checkmark16Regular,
  ChevronDown20Regular,
  Dismiss16Regular,
  DocumentBulletList16Regular,
  ArrowReply16Regular,
  FolderOpen16Regular,
  MoreHorizontal20Regular,
  Open16Regular,
  Play16Filled,
  Stop16Filled,
} from '@fluentui/react-icons'
import type { PetCommand, PetRect, PetSnapshot, PetPose } from '../../../shared/desktop-pet-api'
import { PetGuide, type GuideDraft } from './PetGuide'
import { DEFAULT_ASSISTANT_NAME } from '../../../shared/assistant-memory'
import { DogArt } from './DogArt'
import { useCompanionIdle, SourceCard, Suggestion, suggestionLabel } from './Companion'
import { PetTodos } from './PetTodos'
import { workspacePermissionText } from '../workspace-chat-strings'
import { isActive, noticeLabel, petError, statusLabel, petSignal } from './presentation'
import '@genoffice/ui/tokens.css'
import './pet.css'

const api = window.desktopPet!
const rectStyle = (rect: PetRect): CSSProperties => ({
  left: rect.x,
  top: rect.y,
  width: rect.width,
  height: rect.height,
})
const isFileDrag = (event: DragEvent) =>
  event.dataTransfer?.types.some((t) => t === 'Files' || t === 'text/plain') === true

function DesktopPet() {
  const [state, setState] = useState<PetSnapshot>()
  const [commandDraft, setCommandDraft] = useState('')
  const [answer, setAnswer] = useState<{ id: string; text: string }>()
  const [sending, setSending] = useState(false)
  const launchTimer = useRef<number | undefined>(undefined)
  const [unread, setUnread] = useState(false)
  const [landing, setLanding] = useState(false)
  const [error, setError] = useState('')
  const [busy, setBusy] = useState(false)
  const [dragging, setDragging] = useState(false)
  const [fileHover, setFileHover] = useState(false)
  const [hover, setHover] = useState(false)
  const [greeting, setGreeting] = useState(true)
  const [guidePose, setGuidePose] = useState<PetPose>('wave')
  const [guideDraft, setGuideDraft] = useState<GuideDraft>()
  const guide = state?.guide
  const [recording, setRecording] = useState(false)
  const speechEpoch = useRef(0)
  const [separate, setSeparate] = useState(false)
  const [sentSeparate, setSentSeparate] = useState(false)
  const sentTimer = useRef<number | undefined>(undefined)
  const [recent, setRecent] = useState(false)
  const [board, setBoard] = useState(false)
  const input = useRef<HTMLTextAreaElement>(null)
  const surface = useRef<HTMLDivElement>(null)
  const latest = useRef<PetSnapshot | undefined>(undefined)
  const locked = useRef(false)
  const submission = useRef<{ key: string; id: string } | undefined>(undefined)
  const gesture = useRef<{ x: number; y: number; moved: boolean } | undefined>(undefined)
  const suppressClick = useRef(false)
  const interactive = useRef(true)
  const open = !!state?.layout.panel
  const zh = !state || /^zh/i.test(state.lang)
  const task = state?.task
  const active = isActive(task)
  const [sideTask, setSideTask] = useState(false)
  const pending = sideTask ? undefined : task?.permission
  const question = sideTask ? undefined : task?.question
  const draft = question ? (answer?.id === question.id ? answer.text : '') : commandDraft
  const setDraft = (text: string) =>
    question ? setAnswer({ id: question.id, text }) : setCommandDraft(text)
  const noticeId = state?.notice?.id
  const permissionId = pending?.id
  const independent =
    !question && (active || separate || sideTask || !!state?.parallelFiles?.length)
  const files = independent ? (state?.parallelFiles ?? []) : (state?.files ?? [])
  const canSend = !!state && !state.unavailable && !recording && !pending
  const idlePose = useCompanionIdle(
    !!state &&
      !open &&
      !active &&
      !hover &&
      !recent &&
      !dragging &&
      !landing &&
      !fileHover &&
      !unread &&
      !noticeId &&
      !state.suggestion &&
      !greeting,
    state?.preferences.wandering !== false,
  )
  const stopVoice = () => {
    speechEpoch.current++
    api.cancelDictation()
    setRecording(false)
  }
  const status = state ? statusLabel(state, zh) : ''
  const translate = (cn: string, en: string) => (zh ? cn : en)
  const sayError = (e: unknown) => setError(petError(e, /^zh/i.test(latest.current?.lang ?? 'zh')))

  useEffect(() => {
    const receive = (next: PetSnapshot) => {
      const last = latest.current
      if (last && last.serial >= next.serial) return
      if (next.layout.panel && !next.guide) setGuideDraft(undefined)
      if (last && last.scope !== next.scope) {
        submission.current = undefined
        window.clearTimeout(launchTimer.current)
        setSending(false)
        setSeparate(false)
        setSideTask(false)
        setSentSeparate(false)
        setCommandDraft('')
        setAnswer(undefined)
        setRecent(false)
        setUnread(false)
        setError('')
      }
      if (
        !next.botEnabled ||
        next.task?.permission ||
        next.task?.question ||
        last?.scope !== next.scope
      )
        setBoard(false)
      if (
        last?.scope === next.scope &&
        (last.task?.state !== next.task?.state || last.task?.id !== next.task?.id)
      ) {
        setRecent(true)
        setUnread(!next.layout.panel && next.task?.state === 'completed' && !next.task.pending)
      }
      if (next.layout.panel) setUnread(false)
      if (
        last?.layout.panel &&
        !next.layout.panel &&
        next.task?.state === 'completed' &&
        last.task?.id === next.task.id &&
        last.task.state === 'completed'
      )
        setRecent(false)
      if (last?.task?.waitingFor === 'clarification' && next.task?.waitingFor !== 'clarification')
        setAnswer(undefined)
      if (!next.task?.permission && !next.task?.question && next.layout.panel) setSideTask(false)
      if (next.intakeError && next.intakeError !== last?.intakeError)
        setError(petError(next.intakeError, /^zh/i.test(next.lang)))
      if (next.material && next.material.id !== last?.material?.id) {
        setBoard(false)
        if (next.task?.question || next.task?.permission) setSideTask(true)
        setError('')
        if (isActive(next.task)) setSeparate(true)
      }
      latest.current = next
      setState(next)
      document.documentElement.dataset.theme = next.dark ? 'dark' : 'light'
      document.documentElement.lang = next.lang
      document.title = /^zh/i.test(next.lang) ? '大狗桌宠' : 'Desktop BigDog'
    }
    const off = api.onState(receive)
    void api.init().then(receive).catch(sayError)
    const timer = window.setTimeout(() => setGreeting(false), 4900)
    return () => {
      off()
      window.clearTimeout(timer)
      window.clearTimeout(sentTimer.current)
      window.clearTimeout(launchTimer.current)
    }
  }, [])

  useEffect(() => {
    if (!recent) return
    const timer = window.setTimeout(() => setRecent(false), 9000)
    return () => window.clearTimeout(timer)
  }, [recent, task?.state, task?.id])
  useEffect(() => () => stopVoice(), [state?.scope, open, board, permissionId, question?.id])
  useEffect(() => {
    if (!landing) return
    const timer = window.setTimeout(() => setLanding(false), 520)
    return () => window.clearTimeout(timer)
  }, [landing])
  useLayoutEffect(() => {
    if (open && !permissionId && !board) input.current?.focus()
    interactive.current = true
    api.pointer(false)
  }, [open, state?.scope, permissionId, question?.id, board, state?.material?.id, guide?.id])
  useLayoutEffect(() => {
    const node = surface.current
    if (!node || !open) return
    const fit = () => api.fitPanel(node.offsetHeight + 2)
    const observer = new ResizeObserver(fit)
    observer.observe(node)
    fit()
    return () => observer.disconnect()
  }, [open, guide?.id])
  useLayoutEffect(() => {
    const field = input.current
    if (field) {
      field.style.height = 'auto'
      field.style.height = Math.min(70, Math.max(28, field.scrollHeight)) + 'px'
    }
  }, [draft, open, board, permissionId])

  useEffect(() => {
    let dragDepth = 0
    const move = (e: MouseEvent) => {
      if (gesture.current || e.buttons || dragDepth) return
      const hit = !!(e.target as Element | null)?.closest?.('[data-pet-hit]')
      if (interactive.current !== hit) {
        interactive.current = hit
        api.pointer(!hit)
      }
    }
    const enter = (e: DragEvent) => {
      if (!isFileDrag(e)) return
      e.preventDefault()
      dragDepth++
      api.pointer(false)
      interactive.current = true
      setFileHover(true)
    }
    const over = (e: DragEvent) => {
      if (!isFileDrag(e)) return
      e.preventDefault()
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy'
    }
    const leave = () => {
      dragDepth = Math.max(0, dragDepth - 1)
      if (!dragDepth) setFileHover(false)
    }
    const drop = (e: DragEvent) => {
      e.preventDefault()
      dragDepth = 0
      setFileHover(false)
      const current = latest.current
      const files = Array.from(e.dataTransfer?.files ?? [])
      const text = files.length ? '' : e.dataTransfer?.getData('text/plain')?.trim()
      if (!current || (!files.length && !text) || locked.current) return
      if (text && text.length > 8000) {
        void api.expand(true)
        sayError('pet_material_limit')
        return
      }
      locked.current = true
      setBoard(false)
      setBusy(true)
      setError('')
      const receive = files.length
        ? api.drop(current.scope, files)
        : api.expand(true).then(() => api.command(current.scope, { kind: 'quote', text: text! }))
      void receive.catch(sayError).finally(() => {
        locked.current = false
        setBusy(false)
        input.current?.focus()
      })
    }
    const keys = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !e.isComposing && latest.current?.layout.panel)
        void api.expand(false).catch(sayError)
    }
    window.addEventListener('mousemove', move)
    window.addEventListener('dragenter', enter)
    window.addEventListener('dragover', over)
    window.addEventListener('dragleave', leave)
    window.addEventListener('drop', drop)
    window.addEventListener('keydown', keys)
    return () => {
      window.removeEventListener('mousemove', move)
      window.removeEventListener('dragenter', enter)
      window.removeEventListener('dragover', over)
      window.removeEventListener('dragleave', leave)
      window.removeEventListener('drop', drop)
      window.removeEventListener('keydown', keys)
    }
  }, [])

  if (!state)
    return error ? (
      <button className="pet-retry" onClick={() => location.reload()}>
        {translate('重新连接大狗', 'Reconnect')}
      </button>
    ) : null
  const perform = async (action: PetCommand) => {
    if (locked.current) return false
    locked.current = true
    setBusy(true)
    setError('')
    try {
      await api.command(state.scope, action)
      return true
    } catch (e) {
      if (latest.current?.scope === state.scope) sayError(e)
      return false
    } finally {
      setBusy(false)
      locked.current = false
    }
  }
  const voice = async () => {
    if (recording) {
      stopVoice()
      return
    }
    const version = ++speechEpoch.current
    const scope = state.scope
    const questionKey = question?.id
    setError('')
    setRecording(true)
    try {
      const words = await api.dictate(scope)
      if (
        version !== speechEpoch.current ||
        scope !== latest.current?.scope ||
        !latest.current.layout.panel ||
        latest.current.task?.question?.id !== questionKey
      )
        return
      const next = (draft.trimEnd() + (draft.trim() ? ' ' : '') + words).trim()
      if (next.length > 12000) throw new Error('pet_voice_limit')
      setDraft(next)
      if (active && !question) setSeparate(true)
      input.current?.focus()
    } catch (e) {
      if (version === speechEpoch.current && !String(e).includes('pet_voice_cancelled')) sayError(e)
    } finally {
      if (version === speechEpoch.current) setRecording(false)
    }
  }
  const acceptHint = async () => {
    const hint = state.suggestion
    if (
      !hint ||
      !(await perform({ kind: 'acceptSuggestion', id: hint.id })) ||
      latest.current?.scope !== state.scope
    )
      return
    if (hint.kind === 'due') setBoard(true)
    if (hint.kind === 'document' && !draft.trim())
      setCommandDraft(
        translate(
          '检查文档中的遗漏和待完善内容，先给出建议。',
          'Check this document for omissions and suggest improvements.',
        ),
      )
  }
  const send = async () => {
    const text = draft.trim()
    if (!text || !canSend || locked.current) return
    const key = JSON.stringify([
      state.scope,
      question?.id,
      independent,
      state.material?.id,
      text,
      files.map((f) => f.id),
    ])
    const requestId = submission.current?.key === key ? submission.current.id : crypto.randomUUID()
    submission.current = { key, id: requestId }
    // The command and a clarification have separate drafts. Never convert
    // a typed follow-up into a reply when a question arrives.
    setDraft('')
    window.clearTimeout(launchTimer.current)
    setSending(true)
    setRecent(false)
    const accepted = await perform({
      kind: 'send',
      requestId,
      text,
      ...(independent ? { independent: true } : {}),
      ...(!question && state.material ? { materialId: state.material.id } : {}),
      ...(task && question
        ? { reply: { id: task.id, revision: task.revision, confirmationId: question.id } }
        : {}),
    })
    if (latest.current?.scope !== state.scope) return
    if (accepted) {
      submission.current = undefined
      if (!question) setSeparate(false)
      if (independent) setSideTask(false)
      if (independent) {
        setSentSeparate(true)
        window.clearTimeout(sentTimer.current)
        sentTimer.current = window.setTimeout(() => setSentSeparate(false), 3200)
      }
      launchTimer.current = window.setTimeout(() => setSending(false), 480)
    } else {
      setSending(false)
      if (question) setAnswer((prev) => (prev?.text ? prev : { id: question.id, text }))
      else setCommandDraft((prev) => prev || text)
    }
  }
  const begin = (e: ReactPointerEvent<HTMLElement>) => {
    if (e.button !== 0 || !e.isPrimary) return
    suppressClick.current = false
    e.currentTarget.setPointerCapture(e.pointerId)
    gesture.current = { x: e.screenX, y: e.screenY, moved: false }
    api.drag('start')
  }
  const move = (e: ReactPointerEvent<HTMLElement>) => {
    const pointer = gesture.current
    if (!pointer && e.currentTarget.tagName === 'BUTTON') {
      // React only to motion inside the pet, without a global mouse hook.
      const bounds = e.currentTarget.getBoundingClientRect()
      const dx = (e.clientX - bounds.left) / bounds.width - 0.5
      const dy = (e.clientY - bounds.top) / bounds.height - 0.5
      e.currentTarget.style.setProperty('--pet-gaze-x', (dx * 9 - 3).toFixed(1) + 'px')
      e.currentTarget.style.setProperty('--pet-gaze-y', (dy * 7).toFixed(1) + 'px')
    }
    if (!pointer || !e.currentTarget.hasPointerCapture(e.pointerId)) return
    if (!pointer.moved && Math.hypot(e.screenX - pointer.x, e.screenY - pointer.y) < 5) return
    pointer.moved = true
    e.currentTarget
      .closest<HTMLElement>('.pet-stage')
      ?.style.setProperty(
        '--pet-drag-look',
        Math.max(-9, Math.min(0, (e.screenX - pointer.x) / 6 - 4)) + 'px',
      )
    setDragging(true)
    setLanding(false)
    api.drag('move')
  }
  const finish = () => {
    const pointer = gesture.current
    if (!pointer) return
    gesture.current = undefined
    setDragging(false)
    if (pointer.moved) setLanding(true)
    suppressClick.current = pointer.moved
    api.drag(pointer.moved ? 'end' : 'cancel')
  }
  const handle = {
    onPointerDown: begin,
    onPointerMove: move,
    onPointerUp: finish,
    onPointerCancel: finish,
    onLostPointerCapture: finish,
  }
  const { dog, panel, direction } = state.layout
  const notice = state.notice
  const {
    pose: activity,
    caption: caption,
    notice: noticeTarget,
  } = petSignal(
    state,
    {
      dragging,
      landing,
      fileHover,
      greeting,
      hover,
      sleeping: idlePose === 'sleep',
      recent,
      typing: !!draft,
      unread,
      sending,
    },
    zh,
  )
  const showHint =
    !open &&
    !!state.suggestion &&
    !recent &&
    !unread &&
    !active &&
    !notice &&
    !dragging &&
    !fileHover &&
    !landing
  const pose =
    guide && !dragging && !landing && !fileHover
      ? guidePose
      : recording
        ? 'voice'
        : showHint
          ? state.suggestion?.kind === 'due'
            ? 'remind'
            : 'peek'
          : activity === 'idle' && !open
            ? idlePose
            : activity
  const bubble = showHint ? suggestionLabel(state.suggestion!, zh) : caption
  const customName =
    state.assistantName && state.assistantName !== DEFAULT_ASSISTANT_NAME ? state.assistantName : ''
  const panelTitle = translate((customName || '大狗') + '快捷指令', 'Quick commands')
  const taskTarget = task && { id: task.id, revision: task.revision }
  const openFull = () => void perform({ kind: 'openHome' })
  const toggle = () => void api.expand(!open).catch(sayError)
  const problem = task?.state === 'failed' || task?.state === 'interrupted' || !!task?.pending
  const needsOffice = problem || (task?.state === 'waiting_user' && !pending && !question)
  const result = task?.saved[0]
  return (
    <div
      className="pet-stage"
      data-direction={direction}
      data-open={open}
      data-activity={pose}
      data-file-hover={fileHover}
      onContextMenu={(e) => {
        if (
          (e.target as HTMLElement).closest(
            'textarea, input, .pet-summary, .pet-question, .pet-permission-detail',
          )
        )
          return
        e.preventDefault()
        api.menu()
      }}
    >
      {!panel && bubble && !dragging && (
        <button
          className="pet-caption"
          type="button"
          data-pet-hit=""
          onClick={
            noticeTarget ? () => void perform({ kind: 'showNotice', id: noticeTarget }) : toggle
          }
          title={bubble}
        >
          <span className="pet-dot" />
          <span>{bubble}</span>
          {noticeTarget && notice && notice.count > 1 && (
            <b>{notice.count > 9 ? '9+' : notice.count}</b>
          )}
        </button>
      )}
      <button
        type="button"
        className="pet-avatar"
        style={
          {
            ...rectStyle(dog),
            '--pet-walk-left': -Math.max(0, Math.min(42, dog.x - 3)) + 'px',
            '--pet-walk-right':
              Math.max(0, Math.min(42, window.innerWidth - dog.x - dog.width - 3)) + 'px',
          } as CSSProperties
        }
        data-pet-hit=""
        aria-expanded={open}
        aria-label={
          open
            ? translate('收起指令栏', 'Collapse commands')
            : translate('给' + (customName || '大狗') + '下指令', 'Give a command')
        }
        onPointerEnter={() => {
          if (pose !== 'walk') setHover(true)
        }}
        onPointerLeave={() => setHover(false)}
        onClick={(e) => {
          if (!e.detail || (!suppressClick.current && e.detail === 1)) toggle()
        }}
        {...handle}
      >
        <DogArt pose={pose} />
      </button>
      {panel && guide && (
        <section
          className="pet-chat"
          data-pet-hit=""
          style={rectStyle(panel)}
          aria-label={translate('助手引导', 'Assistant setup')}
        >
          <div className="pet-surface" ref={surface}>
            <PetGuide
              key={guide.id}
              guide={guide}
              zh={zh}
              pose={setGuidePose}
              draft={guideDraft}
              onDraft={setGuideDraft}
            />
          </div>
        </section>
      )}
      {panel && !guide && (
        <section
          className="pet-chat"
          data-pet-hit=""
          style={rectStyle(panel)}
          aria-label={panelTitle}
        >
          <div className="pet-surface" ref={surface}>
            <header className="pet-header">
              <div className="pet-grip" {...handle}>
                <span className="pet-dot" />
                <strong className="pet-header-status" role="status" title={status}>
                  {recording
                    ? translate('正在听写…', 'Listening…')
                    : sentSeparate
                      ? translate('独立任务已提交', 'Task sent')
                      : customName && !task
                        ? customName + ' · ' + status
                        : status}
                </strong>
              </div>
              <div className="pet-tools">
                {(task?.question || task?.permission) && !board && (
                  <button
                    type="button"
                    disabled={busy || recording}
                    className="pet-side-task"
                    aria-label={
                      sideTask
                        ? translate('返回原任务', 'Back to original task')
                        : translate('另开独立任务', 'New independent task')
                    }
                    onClick={() => setSideTask((value) => !value)}
                  >
                    {sideTask ? <ArrowReply16Regular /> : <Add16Regular />}
                  </button>
                )}
                {state.hasSession &&
                  !board &&
                  (!active || task?.state === 'interrupted' || task?.state === 'paused') && (
                    <button
                      type="button"
                      aria-label={translate('新任务', 'New task')}
                      title={translate('新任务', 'New task')}
                      onClick={() => void perform({ kind: 'new' })}
                      disabled={busy || !!draft.trim()}
                    >
                      <Add16Regular />
                    </button>
                  )}
                <button
                  type="button"
                  className="pet-open-office"
                  aria-label={translate('打开完整对话', 'Open full chat')}
                  title={translate('在 Office 里继续', 'Continue in Office')}
                  onClick={openFull}
                >
                  Office <Open16Regular />
                </button>
                <button
                  type="button"
                  title={translate('更多操作', 'More actions')}
                  aria-label={translate('更多操作', 'More actions')}
                  onClick={() => api.menu()}
                >
                  <MoreHorizontal20Regular />
                </button>
                <button
                  type="button"
                  title={translate('收起', 'Collapse')}
                  aria-label={translate('收起', 'Collapse')}
                  onClick={toggle}
                >
                  <ChevronDown20Regular />
                </button>
              </div>
            </header>
            {notice && !pending && !question && (
              <div className="pet-notice">
                <button
                  type="button"
                  onClick={() => void perform({ kind: 'showNotice', id: notice.id })}
                >
                  <Alert16Regular />
                  <span>{noticeLabel(notice.kind, zh, notice.work)}</span>
                  {notice.count > 1 && <b>{notice.count > 9 ? '9+' : notice.count}</b>}
                  <Open16Regular />
                </button>
                <button
                  type="button"
                  aria-label={translate('忽略此提醒', 'Dismiss this alert')}
                  onClick={() => void perform({ kind: 'dismissNotice', id: notice.id })}
                >
                  <Dismiss16Regular />
                </button>
              </div>
            )}
            {!board &&
              !pending &&
              !question &&
              !draft.trim() &&
              !recording &&
              !state.material &&
              state.suggestion && (
                <Suggestion
                  hint={state.suggestion}
                  zh={zh}
                  disabled={busy || recording}
                  accept={() => void acceptHint()}
                  dismiss={() =>
                    void perform({ kind: 'dismissSuggestion', id: state.suggestion!.id })
                  }
                />
              )}
            {board && state.botEnabled ? (
              <PetTodos
                key={state.scope}
                scope={state.scope}
                zh={zh}
                noticeId={notice?.id}
                onBack={() => setBoard(false)}
                onOpen={() => void perform({ kind: 'openBot' })}
              />
            ) : (
              <>
                {state.unavailable && (
                  <button
                    className="pet-review"
                    type="button"
                    onClick={() => void perform({ kind: 'retryLoad' })}
                  >
                    {translate('重新连接', 'Reconnect')}
                  </button>
                )}
                {pending && taskTarget && (
                  <section className="pet-approval" aria-label={translate('操作确认', 'Approval')}>
                    <strong>{workspacePermissionText(pending.title, state.lang)}</strong>
                    <div className="pet-permission-detail" tabIndex={0}>
                      {workspacePermissionText(pending.detail, state.lang)}
                    </div>
                    <div className="pet-decisions">
                      {(['deny', 'allow-once', 'allow-round'] as const).map((decision) =>
                        decision === 'allow-round' && !pending.allowRound ? null : (
                          <button
                            key={decision}
                            type="button"
                            disabled={busy}
                            onClick={() =>
                              void perform({
                                kind: 'permission',
                                decision,
                                permissionId: pending.id,
                                target: { ...taskTarget, confirmationId: pending.confirmationId },
                              })
                            }
                          >
                            {decision === 'deny'
                              ? translate('拒绝', 'Deny')
                              : decision === 'allow-round'
                                ? translate('允许本轮', 'This turn')
                                : translate('允许一次', 'Allow once')}
                          </button>
                        ),
                      )}
                    </div>
                  </section>
                )}
                {question && (
                  <div className="pet-question" role="status">
                    {question.text}
                  </div>
                )}
                {state.summary && !active && !problem && (
                  <div className="pet-answer" key={task?.id} data-kind={state.summaryKind}>
                    {state.summaryKind === 'office' ? (
                      <button className="pet-open-answer" type="button" onClick={openFull}>
                        {state.summary}
                        <Open16Regular aria-hidden="true" />
                      </button>
                    ) : (
                      <>
                        {state.summaryKind === 'summary' && (
                          <div className="pet-summary-head">
                            <span>{translate('摘要', 'Summary')}</span>
                            <button type="button" className="pet-open-answer" onClick={openFull}>
                              {translate('查看完整回复', 'Open full reply')}
                              <Open16Regular aria-hidden="true" />
                            </button>
                          </div>
                        )}
                        <p className="pet-summary" aria-live="polite">
                          {state.summary}
                        </p>
                      </>
                    )}
                  </div>
                )}
                {result && taskTarget && (
                  <div className="pet-delivery">
                    <button
                      type="button"
                      className="pet-result"
                      title={result.name}
                      onClick={() =>
                        result.artifactId
                          ? void perform({
                              kind: 'artifact',
                              artifactId: result.artifactId,
                              target: taskTarget,
                            })
                          : openFull()
                      }
                    >
                      <Checkmark16Regular />
                      <span>{result.name}</span>
                      <Open16Regular />
                    </button>
                    {task && task.savedCount > 1 && (
                      <button
                        className="pet-more-files"
                        onClick={openFull}
                        title={translate('在 Office 查看全部成果', 'View all results in Office')}
                      >
                        +{task.savedCount - 1}
                      </button>
                    )}
                  </div>
                )}
                {needsOffice && !sideTask && (
                  <button className="pet-review" type="button" onClick={openFull}>
                    {translate('在 Office 核对任务', 'Review in Office')}
                    <Open16Regular />
                  </button>
                )}
                {error && (
                  <div className="pet-error" role="alert">
                    <span>{error}</span>
                    <button
                      type="button"
                      aria-label={translate('关闭提示', 'Dismiss')}
                      onClick={() => setError('')}
                    >
                      <Dismiss16Regular />
                    </button>
                  </div>
                )}
                {!pending && !state.unavailable && (
                  <div className="pet-composer">
                    {!question && state.material && (
                      <SourceCard
                        source={state.material}
                        zh={zh}
                        disabled={busy || recording}
                        remove={() =>
                          void perform({ kind: 'clearMaterial', id: state.material!.id })
                        }
                        fill={(text) => {
                          if (!draft.trim()) setDraft(text)
                          else if (!draft.includes(text))
                            setDraft((draft + '\n' + text).slice(0, 12000))
                          input.current?.focus()
                        }}
                      />
                    )}
                    {files.length > 0 && !question && (
                      <div className="pet-files" aria-label={translate('任务文件', 'Task files')}>
                        {files.map((file) => (
                          <button
                            key={file.id}
                            type="button"
                            title={file.name}
                            disabled={busy}
                            onClick={() => void perform({ kind: 'removeFile', id: file.id })}
                            aria-label={translate('移除 ', 'Remove ') + file.name}
                          >
                            <DocumentBulletList16Regular />
                            <span>{file.name}</span>
                            <Dismiss16Regular />
                          </button>
                        ))}
                      </div>
                    )}
                    <textarea
                      ref={input}
                      rows={1}
                      value={draft}
                      readOnly={recording}
                      maxLength={12000}
                      placeholder={
                        question
                          ? translate('补充你的回答…', 'Your answer…')
                          : independent
                            ? translate('另开独立任务，不带入上轮文件…', 'New independent task…')
                            : state.material
                              ? translate(
                                  '说说如何处理这段材料…',
                                  'What should I do with this material?',
                                )
                              : files.length
                                ? translate(
                                    '想怎么处理这些文件？',
                                    'What should I do with the files?',
                                  )
                                : translate(
                                    '告诉' + (customName || '大狗') + '要做什么…',
                                    'Give ' + (customName || 'BigDog') + ' a command…',
                                  )
                      }
                      aria-label={
                        question ? translate('回复问题', 'Reply') : translate('任务输入', 'Message')
                      }
                      onChange={(e) => {
                        setDraft(e.currentTarget.value)
                        if (!question) setSeparate((active || separate) && !!e.currentTarget.value)
                      }}
                      onKeyDown={(e) => {
                        if (
                          e.key === 'Enter' &&
                          !e.shiftKey &&
                          !e.nativeEvent.isComposing &&
                          e.keyCode !== 229
                        ) {
                          e.preventDefault()
                          void send()
                        }
                      }}
                    />
                    <div className="pet-input-row">
                      {state.voiceAvailable && (
                        <button
                          type="button"
                          className="pet-mic"
                          aria-pressed={recording}
                          disabled={busy}
                          aria-label={
                            recording
                              ? translate('取消听写', 'Cancel dictation')
                              : translate('语音指令', 'Dictate')
                          }
                          title={
                            recording
                              ? translate('取消听写', 'Cancel dictation')
                              : translate(
                                  '本机听写，确认后发送',
                                  'Local dictation. Review before sending.',
                                )
                          }
                          onClick={() => void voice()}
                        >
                          {recording ? <Stop16Filled /> : <Mic20Regular />}
                        </button>
                      )}
                      {!question && !recording && (
                        <>
                          {(['selection', 'clipboard', 'document'] as const).map((source) => {
                            const name =
                              source === 'selection'
                                ? translate('引用选中文字', 'Use selection')
                                : source === 'document'
                                  ? translate('引用当前文档', 'Use document')
                                  : translate('处理剪贴板', 'Use clipboard')
                            return (
                              <button
                                key={source}
                                type="button"
                                disabled={busy}
                                title={source === 'selection' ? name + ' · Ctrl+Alt+G' : name}
                                aria-label={name}
                                onClick={() => void perform({ kind: 'capture', source })}
                              >
                                {source === 'selection' ? (
                                  <SelectAllOn16Regular />
                                ) : source === 'document' ? (
                                  <Document16Regular />
                                ) : (
                                  <ClipboardPaste16Regular />
                                )}
                              </button>
                            )
                          })}
                          <button
                            type="button"
                            title={translate('添加文件', 'Add files')}
                            aria-label={translate('添加文件', 'Add files')}
                            disabled={busy}
                            onClick={() => void perform({ kind: 'chooseFiles' })}
                          >
                            <Attach20Regular />
                          </button>
                        </>
                      )}
                      {state.botEnabled && !question && !recording && (
                        <button
                          type="button"
                          onClick={() => setBoard(true)}
                          title={translate('Bot 待办', 'Bot to-dos')}
                          aria-label={translate('Bot 待办', 'Bot to-dos')}
                        >
                          <Bot20Regular />
                        </button>
                      )}
                      <span className="pet-workspace" title={state.workspace}>
                        {question ? <ArrowReply16Regular /> : <FolderOpen16Regular />}
                        <span>
                          {question
                            ? translate('回复当前任务', 'Reply to task')
                            : zh && state.workspace === 'Unassigned'
                              ? '默认工作区'
                              : state.workspace || 'Office'}
                        </span>
                      </span>
                      {task?.state === 'paused' && taskTarget && (
                        <button
                          className="pet-play"
                          type="button"
                          disabled={busy}
                          aria-label={translate('继续', 'Resume')}
                          onClick={() => void perform({ kind: 'resume', target: taskTarget })}
                        >
                          <Play16Filled />
                        </button>
                      )}
                      {active && task && taskTarget && (
                        <button
                          className="pet-stop"
                          type="button"
                          aria-label={translate('停止任务', 'Stop task')}
                          title={translate('停止任务', 'Stop task')}
                          disabled={busy || task.state === 'cancelling'}
                          onClick={() =>
                            void perform({
                              kind: 'cancel',
                              target: taskTarget,
                              attempt: task.attempt,
                            })
                          }
                        >
                          <Stop16Filled />
                        </button>
                      )}
                      {!recording && (
                        <button
                          className="pet-submit"
                          type="button"
                          aria-label={
                            independent
                              ? translate('独立发送', 'Send separately')
                              : translate('发送', 'Send')
                          }
                          data-independent={independent}
                          disabled={!canSend || busy || !draft.trim()}
                          onClick={() => void send()}
                        >
                          {independent ? (
                            <span>{translate('另发', 'New')}</span>
                          ) : (
                            <ArrowUp20Filled />
                          )}
                        </button>
                      )}
                    </div>
                  </div>
                )}
              </>
            )}
          </div>
          {fileHover && (
            <div className="pet-dropzone">
              <FolderOpen16Regular />
              {active
                ? translate('松开交给独立任务', 'Drop for an independent task')
                : translate('松开添加到指令', 'Drop to attach')}
            </div>
          )}
        </section>
      )}
    </div>
  )
}

createRoot(document.getElementById('pet-root')!).render(<DesktopPet />)

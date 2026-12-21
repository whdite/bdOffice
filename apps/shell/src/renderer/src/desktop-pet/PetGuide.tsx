import { useEffect, useRef, useState } from 'react'
import {
  ArrowLeft16Regular,
  ArrowRight16Regular,
  Checkmark16Filled,
  ArrowSync16Regular,
  Dismiss16Regular,
  Desktop16Regular,
  ClipboardTask16Regular,
  Sparkle16Filled,
  CheckmarkCircle20Filled,
} from '@fluentui/react-icons'
import type { PetPose, PetSnapshot } from '../../../shared/desktop-pet-api'
import {
  DEFAULT_ASSISTANT_NAME,
  MAX_NAME_LENGTH,
  validName,
  type AssistantChecks,
  type AssistantProfile,
} from '../../../shared/assistant-memory'
import './pet-guide.css'

const api = window.desktopPet!
const poses: PetPose[] = ['wave', 'listen', 'verify', 'done']
export type GuideDraft = { id: string; assistant: string; user: string; step: number }

export function PetGuide({
  guide,
  zh,
  pose,
  draft,
  onDraft,
}: {
  guide: NonNullable<PetSnapshot['guide']>
  zh: boolean
  pose: (pose: PetPose) => void
  draft?: GuideDraft
  onDraft: (draft: GuideDraft) => void
}) {
  const initial = draft?.id === guide.id ? draft : undefined
  const [step, setStep] = useState(initial?.step ?? 0)
  const [assistant, setAssistant] = useState(initial?.assistant ?? guide.profile.assistantName)
  const [user, setUser] = useState(initial?.user ?? guide.profile.userName)
  const [result, setResult] = useState<AssistantProfile>()
  const [checks, setChecks] = useState<AssistantChecks>()
  const [attempt, setAttempt] = useState(0)
  const [error, setError] = useState(false)
  const [saving, setSaving] = useState(false)
  const field = useRef<HTMLInputElement>(null)
  const t = (cn: string, en: string) => (zh ? cn : en)
  const name = assistant.trim() || DEFAULT_ASSISTANT_NAME
  const valid = validName(step === 0 ? assistant.trim() : user.trim())
  const ready = !!checks?.workspace && checks.tasks
  useEffect(() => {
    if (step < 3) onDraft({ id: guide.id, assistant, user, step })
  }, [guide.id, step, assistant, user, onDraft])
  const actionLabel = () => {
    if (step === 0) return t('下一步', 'Next')
    if (step === 1) return t('检查组件', 'Check components')
    if (step === 3) return t('开始使用', 'Get started')
    if (saving) return t('保存中…', 'Saving…')
    if (!checks && !error) return t('检查中…', 'Checking…')
    if (!ready || error) return t('重新检查', 'Retry')
    return t('启动桌宠', 'Start pet')
  }
  useEffect(() => {
    pose(poses[step]!)
    if (step < 2) {
      field.current?.focus()
      field.current?.select()
    }
  }, [step, pose])
  useEffect(() => {
    if (step !== 2) return
    let live = true
    setError(false)
    setChecks(undefined)
    void api
      .checkGuide(guide.id)
      .then((next) => {
        if (live) setChecks(next)
      })
      .catch(() => {
        if (live) setError(true)
      })
    return () => {
      live = false
    }
  }, [step, attempt, guide.id])
  const act = (action: 'dismiss' | 'model') => {
    void api.guideAction(guide.id, action).catch(() => setError(true))
  }
  const next = async () => {
    if (saving) return
    if (step < 2) {
      if (valid) setStep(step + 1)
      return
    }
    if (step === 3) return act('dismiss')
    if (!ready || error) {
      setAttempt((n) => n + 1)
      return
    }
    setSaving(true)
    try {
      const saved = await api.finishGuide(guide.id, {
        assistantName: name,
        userName: user.trim(),
        revision: guide.profile.revision,
      })
      setResult(saved)
      setStep(3)
    } catch {
      setError(true)
    } finally {
      setSaving(false)
    }
  }
  const rows = [
    {
      key: 'workspace',
      icon: Desktop16Regular,
      label: t('Office 工作区', 'Office workspace'),
      ok: checks?.workspace,
      success: t('已连接', 'Connected'),
    },
    {
      key: 'tasks',
      icon: ClipboardTask16Regular,
      label: t('任务记录', 'Task history'),
      ok: checks?.tasks,
      success: t('可读取', 'Available'),
    },
    {
      key: 'model',
      icon: Sparkle16Filled,
      label: t('AI 对话模型', 'Chat model'),
      ok: checks?.model === 'configured',
      success: t('已配置', 'Configured'),
    },
  ]
  return (
    <form
      className="pet-guide"
      onSubmit={(e) => {
        e.preventDefault()
        void next()
      }}
    >
      <header>
        <span className="pet-guide-brand">
          <Sparkle16Filled />{' '}
          {guide.profile.initialized
            ? t('助手设置', 'Assistant setup')
            : t('初次见面', 'Meet your assistant')}
        </span>
        <div
          className="pet-guide-steps"
          aria-label={t('第 ' + (step + 1) + ' 步，共 4 步', 'Step ' + (step + 1) + ' of 4')}
        >
          {poses.map((p, i) => (
            <span key={p} data-state={step === i ? 'active' : i < step ? 'past' : 'next'} />
          ))}
        </div>
        <button
          type="button"
          className="pet-guide-dismiss"
          aria-label={t('关闭引导', 'Close setup')}
          disabled={saving}
          onClick={() => act('dismiss')}
        >
          <Dismiss16Regular />
        </button>
      </header>
      <div key={step} className="pet-guide-page" aria-live="polite">
        {step < 2 ? (
          <>
            <h2>
              {step === 0
                ? t('Hi，很高兴见到您！', 'Hi, nice to meet you!')
                : t('那就叫我' + name + '吧！', 'Call me ' + name + '!')}
            </h2>
            {step === 0 && (
              <p>
                {t(
                  '我是大狗 Office 为您构建的专属 AI 助手。',
                  'I’m your personal AI assistant from BigDog Office.',
                )}
              </p>
            )}
            <label htmlFor="pet-intro-name">
              {step === 0
                ? t('您希望给我起个什么名字？', 'What would you like to call me?')
                : t('我该如何称呼您？', 'What should I call you?')}
            </label>
            <input
              id="pet-intro-name"
              ref={field}
              value={step === 0 ? assistant : user}
              autoComplete="off"
              spellCheck={false}
              maxLength={MAX_NAME_LENGTH}
              aria-invalid={!valid}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && e.nativeEvent.isComposing) e.preventDefault()
              }}
              placeholder={
                step === 0
                  ? DEFAULT_ASSISTANT_NAME
                  : t('例如，小林（可留空）', 'Your name (optional)')
              }
              onChange={(e) =>
                step === 0 ? setAssistant(e.currentTarget.value) : setUser(e.currentTarget.value)
              }
            />
            {!valid && (
              <p role="alert">
                {t('请填写简短的称呼，去掉特殊符号。', 'Use a short name without special symbols.')}
              </p>
            )}
            {step === 1 && (
              <p>
                {t(
                  '之后可在「AI 大狗 → 记忆与会话 → 我的助手」里修改。',
                  'Change these anytime in AI BigDog → Memory → My assistant.',
                )}
              </p>
            )}
          </>
        ) : step === 2 ? (
          <>
            <h2>
              {!checks && !error
                ? t('正在检查必要组件…', 'Checking components…')
                : t('启动检查', 'Startup check')}
            </h2>
            <ul>
              {rows.map(({ key, icon: Icon, label, ok, success }) => (
                <li key={key} data-ready={!!ok}>
                  <Icon />
                  {label}
                  <span>
                    {!checks ? (
                      '…'
                    ) : ok ? (
                      <>
                        <Checkmark16Filled />
                        {success}
                      </>
                    ) : key === 'model' ? (
                      <button type="button" onClick={() => act('model')}>
                        {checks.model === 'unknown'
                          ? t('查看设置', 'Settings')
                          : t('去配置', 'Set up')}
                        <ArrowRight16Regular />
                      </button>
                    ) : (
                      t('未就绪', 'Not ready')
                    )}
                  </span>
                </li>
              ))}
            </ul>
            {checks && checks.model !== 'configured' && (
              <p>
                {t(
                  '您可以先使用桌宠，配置模型后再发送 AI 指令。',
                  'Use the pet now and set up a model before sending AI requests.',
                )}
              </p>
            )}
            {checks && !ready && (
              <p role="alert">
                {t(
                  '请检查工作区和任务记录后重试。',
                  'Check your workspace and task history, then retry.',
                )}
              </p>
            )}
          </>
        ) : (
          <>
            <h2>
              <CheckmarkCircle20Filled />
              {t(result!.assistantName + '启动成功！', result!.assistantName + ' is ready!')}
            </h2>
            <p>
              {t(
                (result!.userName ? result!.userName + '，' : '') +
                  '以后点我就能下达指令。您也可以在 Office 里选中文字，按 Ctrl + Alt + G 交给我。',
                'Click me to give a command, or select text in Office and press Ctrl + Alt + G.',
              )}
            </p>
            {checks?.model !== 'configured' && (
              <button type="button" className="pet-guide-model" onClick={() => act('model')}>
                {t('配置 AI 模型', 'Configure a chat model')}
                <ArrowRight16Regular />
              </button>
            )}
          </>
        )}
        {error && (
          <p role="alert">
            {t('设置未完成，请重试。', 'Setup could not be completed. Please retry.')}
          </p>
        )}
      </div>
      <footer>
        {step === 0 ? (
          <button type="button" onClick={() => act('dismiss')}>
            {t('稍后设置', 'Later')}
          </button>
        ) : (
          step !== 3 && (
            <button
              type="button"
              disabled={saving}
              onClick={() => {
                setChecks(undefined)
                setError(false)
                setStep(step - 1)
              }}
            >
              <ArrowLeft16Regular />
              {t('上一步', 'Back')}
            </button>
          )
        )}
        {step === 2 && checks && ready && !error && (
          <button type="button" disabled={saving} onClick={() => setAttempt((n) => n + 1)}>
            <ArrowSync16Regular />
            {t('复查', 'Recheck')}
          </button>
        )}
        <button
          type="submit"
          className="pet-guide-primary"
          disabled={saving || (step < 2 && !valid) || (step === 2 && !checks && !error)}
        >
          {actionLabel()}
          <ArrowRight16Regular />
        </button>
      </footer>
    </form>
  )
}

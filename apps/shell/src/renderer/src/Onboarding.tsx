import { useCallback, useEffect, useRef, useState } from 'react'
import {
  Apps20Regular,
  ArrowLeft20Regular,
  ArrowRight20Regular,
  ArrowUpRight20Regular,
  Bot20Regular,
  Checkmark16Regular,
  Chat20Regular,
  Key20Regular,
  Person20Regular,
  PlugConnected20Regular,
  TextBulletList20Regular,
  DocumentText20Regular,
  Add16Regular,
} from '@fluentui/react-icons'
import type { OnboardingChoice } from '../../shared/connection-setup-api'
import { useI18n } from './locale'
import { bigDogCopy } from './bigdog-copy'
import { BigDogWebsiteLink } from './BigDogWebsiteLink'
import { ConnectionSetup } from './ConnectionSetup'
import { onboardingCopy } from './onboarding-copy'
import { AccountConnections } from './SettingsModal'
import { BotSettingsPane } from './BotHome'
import { DogIllustration, type DogScene } from './DogIllustration'
import { openGuideTarget, starterTasks, type GuideTarget } from './desktop-guide'
import { WhatsNew } from './WhatsNew'
import appIcon from './assets/app-icon.svg'

interface OnboardingProps {
  onDone: (choice: OnboardingChoice) => Promise<boolean>
  connectionOnly?: boolean
  version?: string
}

function steps(zh: boolean) {
  return [
    {
      id: 'api',
      name: zh ? '设置 API' : 'Set up an API',
      title: zh ? '连接你的 AI 模型' : 'Connect an AI model',
      intro: zh
        ? '选择服务商，填入密钥并测试。也可以直接使用已有账号，稍后再配置模型。'
        : 'Select a provider and test your key. You can use an account instead or set this up later.',
      icon: Key20Regular,
      scene: 'welcome',
    },
    {
      id: 'accounts',
      name: zh ? '连接账号' : 'Connect an account',
      title: zh ? '使用已有的 AI 账号' : 'Use an existing account',
      intro: zh
        ? '选择想使用的服务，按提示登录。API 和账号可以任选一种，不需要重复配置。'
        : 'Choose a service and follow its sign-in flow. You only need one connection, either an account or an API.',
      icon: Person20Regular,
      scene: 'inspect',
    },
    {
      id: 'agent',
      name: zh ? '使用 Agent' : 'Try the Agent',
      title: zh ? '把第一项工作交给大狗' : 'Start with a real task',
      intro: zh
        ? '选一个示例，换成自己的需求。带入对话后可以添加文件，确认内容再发送。'
        : 'Pick an example and make it yours. You can attach files and review your draft before sending it.',
      icon: Chat20Regular,
      scene: 'search',
    },
    {
      id: 'bot',
      name: zh ? '大狗 Bot' : 'BigDog Bot',
      title: zh ? '用大狗 Bot 管理待办' : 'Keep track of what’s next',
      intro: zh
        ? '启用 Bot 后，可以在工作台整理待办、查看通知和管理自动任务。消息接收可单独设置。'
        : 'Use the Bot workspace to organize tasks, see notifications and manage automations. Configure message intake separately.',
      icon: Bot20Regular,
      scene: 'memory',
    },
    {
      id: 'skills',
      name: zh ? '使用 Skill' : 'Use a Skill',
      title: zh ? '把常用做法变成技能' : 'Reuse a familiar workflow',
      intro: zh
        ? '技能是一组可以重复使用的操作说明。选中技能后，大狗会把它和本次任务一起处理。'
        : 'A Skill is a reusable set of instructions. Attach it to a request to apply your usual process.',
      icon: Apps20Regular,
      scene: 'inspect',
    },
  ] as const
}

function GuideDraft({
  zh,
  sendToAgent,
  disabled,
}: {
  zh: boolean
  sendToAgent: (text: string) => void
  disabled: boolean
}) {
  const tasks = starterTasks(zh, false)
  const [text, setText] = useState<string>(tasks[0][1])
  return (
    <div className="tour-task">
      <div className="tour-chips">
        {tasks.map(([label, prompt]) => (
          <button
            type="button"
            key={label}
            aria-pressed={text === prompt}
            onClick={() => setText(prompt)}
          >
            {label}
          </button>
        ))}
      </div>
      <label htmlFor="tour-draft">{zh ? '试写一条指令' : 'Your request'}</label>
      <textarea
        id="tour-draft"
        rows={4}
        value={text}
        onChange={(e) => setText(e.target.value)}
        maxLength={4000}
      />
      <div className="tour-actions">
        <button
          type="button"
          className="desk-action"
          disabled={disabled || !text.trim()}
          onClick={() => sendToAgent(text.trim())}
        >
          {zh ? '带入 Agent 对话' : 'Open draft in Agent'}
          <ArrowUpRight20Regular />
        </button>
      </div>
      <p className="tour-note">
        {zh
          ? '发送后，可在对话中跟踪执行、停止任务，并核对生成的文件和保存状态。'
          : 'After sending, follow progress, stop a running task, and check the files and save status in the conversation.'}
      </p>
    </div>
  )
}

function GuideSkills({ zh, visit }: { zh: boolean; visit: (target: GuideTarget) => void }) {
  return (
    <div className="tour-skills">
      <ol>
        <li>
          <span>
            <Apps20Regular />
          </span>
          <div>
            <b>{zh ? '先选一种工作方式' : 'Choose a workflow'}</b>
            <p>
              {zh
                ? '在「设置 → 技能」里查看已有技能，或从本地目录和 ZIP 导入。'
                : 'Browse Settings → Skills or import a skill from a folder or ZIP.'}
            </p>
          </div>
        </li>
        <li>
          <span>
            <Add16Regular />
          </span>
          <div>
            <b>{zh ? '在输入框旁点「＋」' : 'Click + beside the composer'}</b>
            <p>
              {zh
                ? '在 Agent 对话中勾选技能。发送前可以移除已选技能。'
                : 'Choose a Skill for the current request. You can remove it before sending.'}
            </p>
          </div>
        </li>
        <li>
          <span>
            <DocumentText20Regular />
          </span>
          <div>
            <b>{zh ? '补充材料和交付要求' : 'Add your files and goal'}</b>
            <p>
              {zh
                ? '例如，按团队模板把这份会议纪要整理成项目周报。'
                : 'For example, turn these meeting notes into a project report using our team template.'}
            </p>
          </div>
        </li>
      </ol>
      <div className="tour-actions">
        <button className="desk-action" type="button" onClick={() => visit('skills')}>
          {zh ? '打开技能库' : 'Browse skills'}
          <ArrowUpRight20Regular />
        </button>
        <button className="desk-secondary" type="button" onClick={() => visit('integrations')}>
          <PlugConnected20Regular />
          {zh ? '接入外部助手' : 'Connect other assistants'}
        </button>
      </div>
    </div>
  )
}

export function Onboarding({ onDone, connectionOnly = false, version = '' }: OnboardingProps) {
  const { lang, t } = useI18n()
  const zh = lang.startsWith('zh')
  const copy = onboardingCopy(lang)
  const list = steps(zh)
  const [index, setIndex] = useState(0)
  const [choice, setChoice] = useState<OnboardingChoice>('skipped')
  const [error, setError] = useState(false)
  const [submitting, setSubmitting] = useState(false)
  const [commitBusy, setCommitBusy] = useState(false)
  const [showLog, setShowLog] = useState(false)
  const busy = submitting || commitBusy
  const card = useRef<HTMLDivElement>(null)
  const content = useRef<HTMLDivElement>(null)
  const finishing = useRef(false)
  const current = list[index]!
  const finish = useCallback(
    async (next: OnboardingChoice) => {
      if (finishing.current) return false
      finishing.current = true
      setSubmitting(true)
      setError(false)
      try {
        const ok = await onDone(next)
        setError(!ok)
        return ok
      } catch {
        setError(true)
        return false
      } finally {
        finishing.current = false
        setSubmitting(false)
      }
    },
    [onDone],
  )
  const visit = async (target: GuideTarget, prompt?: string) => {
    if (busy || !(await finish(choice))) return
    if (target === 'aiModel') void window.aiOffice.openModelSettings()
    else openGuideTarget(target, prompt)
  }
  const skip = () => {
    if (!busy) void finish(choice)
  }
  const go = (to: number) => {
    if (!busy && !connectionOnly) {
      setIndex(Math.max(0, Math.min(list.length - 1, to)))
      setError(false)
    }
  }
  useEffect(() => {
    if (content.current) content.current.scrollTop = 0
    if (card.current && !card.current.contains(document.activeElement)) card.current.focus()
  }, [index])
  useEffect(() => {
    const key = (event: KeyboardEvent) => {
      if (showLog || event.defaultPrevented || event.isComposing || !card.current) return
      if (event.key === 'Escape') {
        if (
          event.target instanceof HTMLOptionElement ||
          (typeof CSS !== 'undefined' &&
            CSS.supports('selector(select:open)') &&
            document.querySelector('select:open'))
        )
          return
        event.preventDefault()
        skip()
        return
      }
      if (event.key === 'Tab') {
        const controls = [
          ...card.current.querySelectorAll<HTMLElement>(
            'button:enabled, a[href], input:enabled, select:enabled, textarea:enabled, summary, [tabindex="0"]',
          ),
        ].filter(
          (el) =>
            !el.closest('[hidden],[inert]') &&
            (!el.closest('details:not([open])') || el.tagName === 'SUMMARY'),
        )
        const from = controls.indexOf(document.activeElement as HTMLElement)
        if (from < 0 || (event.shiftKey ? from === 0 : from === controls.length - 1)) {
          event.preventDefault()
          ;(event.shiftKey ? controls.at(-1) : controls[0])?.focus()
        }
        return
      }
      if (
        event.target instanceof HTMLElement &&
        event.target.closest('input,textarea,select,button,a,summary,[contenteditable=true]')
      )
        return
      if (event.key === 'ArrowRight' || event.key === 'Enter') go(index + 1)
      if (event.key === 'ArrowLeft') go(index - 1)
    }
    window.addEventListener('keydown', key)
    return () => window.removeEventListener('keydown', key)
  })
  const advanceConnection = async (next: OnboardingChoice) => {
    if (connectionOnly) return finish(next)
    setChoice(next)
    setIndex(2)
    return true
  }
  const last = index === list.length - 1

  return (
    <>
      <div
        className={'onb-overlay desk-tour' + (connectionOnly ? ' is-connect' : '')}
        role="dialog"
        aria-modal="true"
        aria-labelledby="tour-title"
        inert={showLog}
      >
        <div ref={card} className="tour-layout" tabIndex={-1}>
          {!connectionOnly && (
            <aside className="tour-rail">
              <div className="tour-brand">
                <img src={appIcon} alt="" />
                {zh ? '大狗 Office' : 'BigDogOffice'}
              </div>
              <h1>{zh ? '快速上手' : 'Get started'}</h1>
              <nav aria-label={zh ? '引导步骤' : 'Getting started'}>
                {list.map(({ id, name, icon: Icon }, i) => (
                  <button
                    key={id}
                    type="button"
                    className="tour-step"
                    data-step={id}
                    aria-current={index === i ? 'step' : undefined}
                    disabled={busy}
                    onClick={() => go(i)}
                  >
                    <span>
                      <Icon aria-hidden="true" />
                    </span>
                    <b>{name}</b>
                    {i === 0 && choice !== 'skipped' && <Checkmark16Regular />}
                  </button>
                ))}
              </nav>
              <div className="tour-rail-bottom">
                <button
                  className="tour-release"
                  type="button"
                  disabled={busy}
                  onClick={() => setShowLog(true)}
                >
                  <TextBulletList20Regular />
                  <b>
                    {zh ? '本次更新' : 'What’s new'} {version && `· ${version}`}
                  </b>
                  <span>
                    {zh
                      ? 'PPT 动效、六引擎协作、一键集成和 Android 0.2.0。'
                      : 'Motion, Office automation and Android 0.2.0.'}
                  </span>
                </button>
                <BigDogWebsiteLink className="tour-site" />
              </div>
            </aside>
          )}
          <section className="tour-stage">
            <header className="tour-top">
              <span>
                {connectionOnly
                  ? zh
                    ? 'AI 连接'
                    : 'AI connection'
                  : t('onbStepAria', { n: index + 1, total: list.length })}
              </span>
              {!connectionOnly && (
                <div className="tour-progress" aria-hidden="true">
                  {list.map((s, i) => (
                    <i key={s.id} data-active={i <= index} />
                  ))}
                </div>
              )}
              <button type="button" className="onb-skip" disabled={busy} onClick={skip}>
                {connectionOnly ? (zh ? '暂不设置' : 'Not now') : zh ? '跳过引导' : 'Skip tour'}
              </button>
            </header>
            <div className="tour-content" ref={content}>
              <div className="tour-page" key={current.id}>
                <div className="tour-intro">
                  <div>
                    <h2 className="onb-title" id="tour-title">
                      {connectionOnly ? copy.connectTitle : current.title}
                    </h2>
                    <p>{connectionOnly ? copy.connectSubtitle : current.intro}</p>
                  </div>
                  <DogIllustration scene={current.scene as DogScene} className="tour-scene" />
                </div>
                {index === 0 && (
                  <ConnectionSetup
                    onCommitBusy={setCommitBusy}
                    onDone={advanceConnection}
                    onOpenSettings={() => void visit('aiModel')}
                    tour={!connectionOnly}
                  />
                )}
                {index === 1 && (
                  <div className="tour-accounts">
                    <AccountConnections page="accounts" lang={lang} />
                  </div>
                )}
                {index === 2 && (
                  <GuideDraft
                    zh={zh}
                    sendToAgent={(prompt) => void visit('agent', prompt)}
                    disabled={busy}
                  />
                )}
                {index === 3 && <BotSettingsPane onOpen={() => void visit('bot')} />}
                {index === 4 && <GuideSkills zh={zh} visit={(target) => void visit(target)} />}
                {index === 4 && (
                  <details className="tour-credits">
                    <summary>{bigDogCopy(lang).credits}</summary>
                    <p>{bigDogCopy(lang).attribution}</p>
                  </details>
                )}
              </div>
            </div>
            {error && (
              <p className="tour-error" role="alert">
                {copy.finishFailed}
              </p>
            )}
            {!connectionOnly && (
              <footer className="onb-nav">
                {index > 0 && (
                  <button
                    type="button"
                    className="desk-secondary"
                    disabled={busy}
                    onClick={() => go(index - 1)}
                  >
                    <ArrowLeft20Regular />
                    {zh ? '上一步' : 'Back'}
                  </button>
                )}
                {index === 0 && (
                  <button type="button" className="onb-link" disabled={busy} onClick={() => go(2)}>
                    {zh ? '先试用 Agent' : 'Explore Agent first'}
                  </button>
                )}
                <button
                  type="button"
                  className="desk-action onb-next"
                  disabled={busy}
                  onClick={() => (last ? skip() : go(index + 1))}
                >
                  {last
                    ? zh
                      ? '进入首页'
                      : 'Finish'
                    : index === 0
                      ? zh
                        ? '用账号连接'
                        : 'Connect an account'
                      : zh
                        ? '下一步'
                        : 'Next'}
                  <ArrowRight20Regular />
                </button>
              </footer>
            )}
          </section>
        </div>
      </div>
      {showLog && <WhatsNew version={version} onClose={() => setShowLog(false)} />}
    </>
  )
}

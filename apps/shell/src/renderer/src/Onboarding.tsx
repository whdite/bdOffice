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
  Sparkle20Regular,
  Mic20Regular,
  Flash20Regular,
  Cloud20Regular,
  Share20Regular,
  People20Regular,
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
        ? '在首页指令栏或 AI 大狗里输入需求，也可直接拖入文件或整个文件夹。回复实时流式呈现，写文件前会在输入框上方停靠确认。'
        : 'Type in the Home command bar or AI BigDog, or drop files and folders directly. Replies stream live and write approvals stay pinned above the composer.',
      icon: Chat20Regular,
      scene: 'search',
    },
    {
      id: 'pet',
      name: zh ? '大狗桌宠' : 'Desktop pet',
      title: zh ? '让大狗常驻桌面随叫随到' : 'Keep BigDog right on your desktop',
      intro: zh
        ? '在「设置 → 实验功能」开启桌宠。不用切窗口，划词按 Ctrl + Alt + G、拖文字、按需处理剪贴板或 Windows 本地听写就能交代任务。'
        : 'Enable the desktop companion in Settings → Experimental features. Press Ctrl + Alt + G on editor selections, drop text, read clipboard on request or dictate locally on Windows.',
      icon: Sparkle20Regular,
      scene: 'welcome',
    },
    {
      id: 'bot',
      name: zh ? '大狗 Bot' : 'BigDog Bot',
      title: zh ? '从收件、待办到成果交付' : 'From inbox and tasks to delivery',
      intro: zh
        ? '启用 Bot 后，可在看板整理待办、安排提醒与定时汇总；开启微信只读收件后可将消息和附件转为待办，并配合手机端跨网跟进。'
        : 'Organize tasks, reminders and scheduled digests on the Bot board. Optional receive-only WeChat intake turns messages into tasks that you can also follow on Android.',
      icon: Bot20Regular,
      scene: 'memory',
    },
    {
      id: 'cloud',
      name: zh ? '个人云空间' : 'Cloud space',
      title: zh ? '随时随地下载分享，邀请好友一起改' : 'Download, share and co-edit from anywhere',
      intro: zh
        ? '在左侧栏进入「个人空间」上传创作或固定离线项目；原电脑关机也能通过浏览器随时下载与分享，并邀请好友在各自的大狗中共同编辑。'
        : 'Open Personal space in the sidebar to upload projects or pin offline mirrors; download and share from any browser even when your PC is off, and invite friends to co-edit locally.',
      icon: Cloud20Regular,
      scene: 'welcome',
    },
    {
      id: 'skills',
      name: zh ? '技能与集成' : 'Skills & MCP',
      title: zh ? '复用技能，也接入其他 AI 助手' : 'Reuse skills and connect coding agents',
      intro: zh
        ? '在对话框勾选技能复用团队流程，或在「设置 → 集成」一键为 Claude Code、Codex、Orca、OpenCode、WorkBuddy 安装 Skill 与本地 MCP。'
        : 'Attach reusable skills in chat, or use Settings → Integrations to set up Skill + CLI or local stdio MCP for Claude Code, Codex, Orca, OpenCode and WorkBuddy.',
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

function GuidePet({ zh, visit }: { zh: boolean; visit: (target: GuideTarget) => void }) {
  return (
    <div className="tour-skills">
      <ol>
        <li>
          <span>
            <Sparkle20Regular />
          </span>
          <div>
            <b>{zh ? '初次见面，设定彼此称呼' : 'Set names on first launch'}</b>
            <p>
              {zh
                ? '首次开启桌宠可按四步给助手起名并填写对你的称呼，随时在「记忆与会话 → 我的助手」调整。'
                : 'Name your assistant and how it addresses you in four quick steps, and update anytime in Memory & sessions → My assistant.'}
            </p>
          </div>
        </li>
        <li>
          <span>
            <Mic20Regular />
          </span>
          <div>
            <b>{zh ? '划词、拖字、剪贴板与本地听写' : 'Selection, drag, clipboard & local dictation'}</b>
            <p>
              {zh
                ? '编辑器中选中内容按 Ctrl + Alt + G，或拖文字给大狗；点击「处理剪贴板」才读取一次文本；Windows 支持本地听写核对后再发送。'
                : 'Press Ctrl + Alt + G on an editor selection or drop text onto BigDog. Clipboard is read only on click; Windows supports local dictation before sending.'}
            </p>
          </div>
        </li>
        <li>
          <span>
            <Flash20Regular />
          </span>
          <div>
            <b>{zh ? '零额度本地主动建议' : 'Local proactive suggestions (zero model cost)'}</b>
            <p>
              {zh
                ? '开启后可提醒临期待办、4 分钟未保存文档和 48 小时待跟进任务，支持暂缓提醒、关闭走动或减少动态。'
                : 'Surfaces upcoming Bot reminders, unsaved documents and interrupted tasks locally without calling a model. Snooze reminders or turn off walking anytime.'}
            </p>
          </div>
        </li>
      </ol>
      <div className="tour-actions">
        <button className="desk-action" type="button" onClick={() => visit('experiments')}>
          {zh ? '开启或设置桌宠' : 'Open pet settings'}
          <ArrowUpRight20Regular />
        </button>
        <button className="desk-secondary" type="button" onClick={() => visit('agent')}>
          <Chat20Regular />
          {zh ? '前往 AI 大狗' : 'Open AI BigDog'}
        </button>
      </div>
    </div>
  )
}

function GuideCloud({ zh, onFinish }: { zh: boolean; onFinish: () => void }) {
  return (
    <div className="tour-skills">
      <ol>
        <li>
          <span>
            <Cloud20Regular />
          </span>
          <div>
            <b>{zh ? '上传创作，任意浏览器随时下载' : 'Upload once, download from any browser'}</b>
            <p>
              {zh
                ? '在首页左侧「个人空间」登录独立个人账号上传文件或文件夹；原电脑关机后，在手机或其他电脑浏览器里也能预览、下载并查看每版修改日志。'
                : 'Sign in under Personal space on Home to upload files or folders. Preview, download exact versions and review logs in any browser even when your PC is off.'}
            </p>
          </div>
        </li>
        <li>
          <span>
            <Share20Regular />
          </span>
          <div>
            <b>{zh ? '项目、单文件与协作组灵活分享' : 'Share projects, single files or groups'}</b>
            <p>
              {zh
                ? '按用户号精准邀请，或生成短期单次邀请链接；可区分查看者、项目编辑者与单文件编辑者，受限文档可关闭目录继承，随时撤权。'
                : 'Invite by user ID or a short-lived single-use link, choose Viewer, Project editor or Single-file editor roles, and revoke access anytime.'}
            </p>
          </div>
        </li>
        <li>
          <span>
            <People20Regular />
          </span>
          <div>
            <b>{zh ? '邀请好友本地共同编辑，冲突不覆盖' : 'Co-edit locally with friends without silent overwrites'}</b>
            <p>
              {zh
                ? '好友在自己的大狗 Office 打开授权镜像即可编辑或让 AI 协助改稿并提交；多人同时修改同一文件时保留双方改动，支持本地比对或保留两份。'
                : 'Friends edit their authorized mirror locally in BigDogOffice and submit new versions. Concurrent edits never silently overwrite — compare, merge locally or keep both.'}
            </p>
          </div>
        </li>
      </ol>
      <div className="tour-actions">
        <button className="desk-action" type="button" onClick={onFinish}>
          {zh ? '进入首页查看个人空间' : 'Go to Home to explore Cloud space'}
          <ArrowUpRight20Regular />
        </button>
      </div>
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
                      ? '大狗桌宠、个人云空间协同、1.3.5 界面与流式对话升级及 WPS 互通。'
                      : 'Desktop pet, Personal cloud co-editing, 1.3.5 UI & streaming, and WPS export.'}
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
                {index === 3 && <GuidePet zh={zh} visit={(target) => void visit(target)} />}
                {index === 4 && <BotSettingsPane onOpen={() => void visit('bot')} />}
                {index === 5 && <GuideCloud zh={zh} onFinish={skip} />}
                {index === 6 && <GuideSkills zh={zh} visit={(target) => void visit(target)} />}
                {index === 6 && (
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

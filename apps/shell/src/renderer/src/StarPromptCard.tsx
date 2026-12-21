import { useEffect, useRef, useState } from 'react'
import { ArrowUpRight16Regular, Dismiss16Regular, Star24Filled } from '@fluentui/react-icons'
import { BIGDOG_REPOSITORY_URL } from '../../shared/bigdog-release'
import { useI18n } from './locale'
import './star-prompt.css'

const START_DELAY = 3000
const BLOCKING_UI =
  '[aria-modal="true"],dialog[open],.modal-overlay,[role="menu"],.home-drop-overlay'

// Mounted only on the visible file home, after onboarding and release notices.
export function StarPromptCard() {
  const { t, lang } = useI18n()
  const [visible, setVisible] = useState(false)
  const [never, setNever] = useState(false)
  const [saving, setSaving] = useState(false)
  const [problem, setProblem] = useState<'save' | 'open'>()
  const panel = useRef<HTMLElement>(null)
  useEffect(() => {
    let stopped = false
    let timer: number | undefined
    let due = Date.now() + START_DELAY
    let checking = false
    function schedule() {
      window.clearTimeout(timer)
      if (stopped || checking || document.hidden || !document.hasFocus()) return
      timer = window.setTimeout(check, Math.max(0, due - Date.now()))
    }
    async function check() {
      if (stopped || document.hidden || !document.hasFocus()) return
      if (
        document.querySelector(BLOCKING_UI) ||
        document.activeElement?.matches('input:focus,textarea:focus,[contenteditable=true]:focus')
      ) {
        due = Date.now() + START_DELAY
        schedule()
        return
      }
      checking = true
      try {
        const result = await window.aiOffice.starPromptShouldShow()
        if (stopped) return
        if (result.show) {
          setProblem(undefined)
          setNever(false)
          setVisible(true)
        }
        if (!result.retryAfterMs) {
          stopped = true
          return
        }
        due = Date.now() + result.retryAfterMs
      } catch {
        // An optional prompt must never interrupt startup if settings are unavailable.
        stopped = true
      } finally {
        checking = false
        schedule()
      }
    }
    schedule()
    document.addEventListener('visibilitychange', schedule)
    window.addEventListener('focus', schedule)
    return () => {
      stopped = true
      window.clearTimeout(timer)
      document.removeEventListener('visibilitychange', schedule)
      window.removeEventListener('focus', schedule)
    }
  }, [])
  useEffect(() => {
    if (!visible) return
    const dismiss = () => setVisible(false)
    const outside = (event: PointerEvent) => {
      if (!panel.current?.contains(event.target as Node)) dismiss()
    }
    const escape = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !document.querySelector(BLOCKING_UI)) dismiss()
    }
    const timer = window.setInterval(() => {
      if (!panel.current?.matches(':hover,:focus-within')) dismiss()
    }, 30000)
    window.addEventListener('keydown', escape)
    window.addEventListener('pointerdown', outside, true)
    return () => {
      window.clearInterval(timer)
      window.removeEventListener('keydown', escape)
      window.removeEventListener('pointerdown', outside, true)
    }
  }, [visible])

  async function setPreference(checked: boolean) {
    setSaving(true)
    setProblem(undefined)
    try {
      await window.aiOffice.starPromptAction(checked ? 'never' : 'remind')
      setNever(checked)
    } catch {
      setProblem('save')
    } finally {
      setSaving(false)
    }
  }
  async function open() {
    try {
      await window.aiOffice.openGitHubRepo()
      setVisible(false)
    } catch {
      setProblem('open')
    }
  }
  if (!visible) return null
  const zh = lang.startsWith('zh')
  return (
    <aside className="star-prompt" ref={panel} aria-labelledby="star-prompt-title">
      <button
        type="button"
        className="star-prompt-close"
        title={t('starPromptLater')}
        aria-label={t('starPromptLater')}
        onClick={() => setVisible(false)}
      >
        <Dismiss16Regular />
      </button>
      <div className="star-prompt-icon" aria-hidden="true">
        <Star24Filled />
      </div>
      <div className="star-prompt-copy">
        <strong id="star-prompt-title">{t('starPromptTitle')}</strong>
        <p>{t('starPromptBody')}</p>
        <button
          type="button"
          className="star-prompt-link"
          title={BIGDOG_REPOSITORY_URL}
          onClick={open}
        >
          <bdi dir="ltr">{BIGDOG_REPOSITORY_URL.replace('https://', '')}</bdi>
          <ArrowUpRight16Regular />
        </button>
      </div>
      <div className="star-prompt-actions">
        <label>
          <input
            type="checkbox"
            checked={never}
            disabled={saving}
            onChange={(e) => void setPreference(e.currentTarget.checked)}
          />
          {t('starPromptNever')}
        </label>
        <button type="button" className="desk-action" onClick={open}>
          <svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">
            <path d="M12 .7a11.6 11.6 0 0 0-3.67 22.6c.58.1.79-.25.79-.56v-2.18c-3.23.71-3.91-1.37-3.91-1.37-.53-1.34-1.3-1.7-1.3-1.7-1.05-.72.08-.71.08-.71 1.17.08 1.79 1.2 1.79 1.2 1.04 1.76 2.72 1.26 3.38.96.1-.74.4-1.26.74-1.55-2.58-.29-5.29-1.29-5.29-5.74 0-1.27.45-2.3 1.2-3.12-.12-.29-.52-1.48.11-3.08 0 0 .98-.31 3.2 1.19a11.1 11.1 0 0 1 5.8 0c2.22-1.5 3.2-1.19 3.2-1.19.63 1.6.23 2.79.11 3.08a4.5 4.5 0 0 1 1.2 3.12c0 4.46-2.72 5.44-5.31 5.73.42.36.79 1.07.79 2.16v3.2c0 .31.21.67.8.56A11.6 11.6 0 0 0 12 .7Z" />
          </svg>
          {t('starPromptGo')}
        </button>
      </div>
      {problem && (
        <small role="alert">
          {problem === 'save'
            ? zh
              ? '未能保存偏好，请重试。'
              : 'Could not save this preference.'
            : zh
              ? '请复制链接到浏览器打开。'
              : 'Copy this link to your browser.'}{' '}
          {problem === 'open' && BIGDOG_REPOSITORY_URL}
        </small>
      )}
    </aside>
  )
}

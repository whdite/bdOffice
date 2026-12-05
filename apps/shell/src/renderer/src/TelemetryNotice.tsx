import { useEffect, useRef, useState } from 'react'
import { useI18n } from './locale'
import { telemetryCopy } from './telemetry-copy'
import type { TelemetryStatus } from '../../shared/telemetry-protocol'
import './telemetry-notice.css'

export function TelemetryNotice({
  status,
  onAccept,
}: {
  status: TelemetryStatus
  onAccept(experience: boolean): Promise<boolean>
}) {
  const { lang } = useI18n(),
    copy = telemetryCopy(lang)
  const [experience, setExperience] = useState(false),
    [busy, setBusy] = useState(false),
    [error, setError] = useState(false)
  const card = useRef<HTMLDivElement>(null)
  useEffect(() => {
    card.current?.focus()
  }, [])
  const submit = async () => {
    if (busy) return
    setBusy(true)
    setError(false)
    try {
      if (!(await onAccept(experience))) setError(true)
    } catch {
      setError(true)
    } finally {
      setBusy(false)
    }
  }
  return (
    <div className="telemetry-overlay">
      <div
        ref={card}
        tabIndex={-1}
        className="telemetry-card"
        role="dialog"
        aria-modal="true"
        aria-labelledby="telemetry-title"
        onKeyDown={(e) => {
          if (e.key === 'Tab') {
            const nodes = [
              ...card.current!.querySelectorAll<HTMLElement>(
                'button:not(:disabled),input:not(:disabled)',
              ),
            ]
            if (!nodes.length) return
            const first = nodes[0]!,
              last = nodes.at(-1)!
            if (
              e.shiftKey &&
              (document.activeElement === first || document.activeElement === card.current)
            ) {
              e.preventDefault()
              last.focus()
            } else if (
              !e.shiftKey &&
              (document.activeElement === last || document.activeElement === card.current)
            ) {
              e.preventDefault()
              first.focus()
            }
          }
        }}
      >
        <div className="telemetry-symbol" aria-hidden="true">
          <svg viewBox="0 0 40 40">
            <rect x="5" y="5" width="30" height="30" rx="10" fill="currentColor" opacity=".15" />
            <path
              d="M12 24l5-5 4 4 7-9M12 30h16"
              stroke="currentColor"
              strokeWidth="2.4"
              strokeLinecap="round"
              strokeLinejoin="round"
              fill="none"
            />
          </svg>
        </div>
        <h2 id="telemetry-title">{copy.title}</h2>
        <p className="telemetry-intro">{copy.intro}</p>
        <section className="telemetry-basic">
          <div className="telemetry-row-title">
            <strong>{copy.basic}</strong>
            <span>{copy.once}</span>
          </div>
          <p>{copy.basicDesc}</p>
        </section>
        <label className={`telemetry-plan${experience ? ' chosen' : ''}`}>
          <input
            type="checkbox"
            checked={experience}
            disabled={busy}
            onChange={(e) => setExperience(e.target.checked)}
          />
          <span>
            <strong>{copy.plan}</strong>
            <span>{copy.planDesc}</span>
          </span>
        </label>
        <p className="telemetry-privacy">{copy.privacy}</p>
        {!status.reportingBuild && <p className="telemetry-dev">{copy.dev}</p>}
        {error && (
          <p role="alert" className="telemetry-error">
            {copy.failed}
          </p>
        )}
        <button
          type="button"
          className="telemetry-continue"
          disabled={busy}
          onClick={() => void submit()}
        >
          {copy.continue}
        </button>
      </div>
    </div>
  )
}

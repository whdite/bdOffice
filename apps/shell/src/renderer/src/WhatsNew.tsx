import { useEffect, useRef, useState } from 'react'
import groupCode from './assets/wechat-1.3.6.png'
import {
  Apps20Regular,
  Bot20Regular,
  DocumentText20Regular,
  Table20Regular,
  SlideLayout20Regular,
  DocumentPdf20Regular,
  Phone20Regular,
  Dismiss20Regular,
} from '@fluentui/react-icons'
import { createPortal } from 'react-dom'
import { useI18n } from './locale'
import { useModalFocus } from './use-modal-focus'
import { DogIllustration } from './DogIllustration'

import { releaseHighlights } from './release-highlights'
const symbols = [
  Bot20Regular, DocumentText20Regular, Table20Regular, SlideLayout20Regular,
  DocumentPdf20Regular, Phone20Regular,
]

export function WhatsNew({
  version,
  onClose,
  onShown,
}: {
  version: string
  onClose: () => void
  onShown?: () => void
}) {
  const { lang } = useI18n()
  const zh = lang.startsWith('zh')
  const [zoom, setZoom] = useState(false)
  const groupVisible = version === '1.3.6'
  const panel = useRef<HTMLDivElement>(null)
  const primary = useRef<HTMLButtonElement>(null)
  useModalFocus(panel, primary, onClose)
  const reported = useRef(false)
  useEffect(() => {
    if (!onShown || reported.current) return
    // A startup with a document in front should not consume the notice.
    let frame = 0
    const report = () => {
      cancelAnimationFrame(frame)
      if (document.visibilityState !== 'visible' || reported.current) return
      frame = requestAnimationFrame(() => {
        if (
          !panel.current?.getClientRects().length ||
          reported.current ||
          document.visibilityState !== 'visible'
        )
          return
        reported.current = true
        onShown()
      })
    }
    report()
    document.addEventListener('visibilitychange', report)
    return () => {
      cancelAnimationFrame(frame)
      document.removeEventListener('visibilitychange', report)
    }
  }, [onShown])
  const close = () => {
    if (!reported.current) {
      reported.current = true
      onShown?.()
    }
    onClose()
  }
  return createPortal(
    <div
      className="release-log-layer"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) close()
      }}
    >
      <div
        ref={panel}
        className="release-log"
        role="dialog"
        aria-modal="true"
        aria-labelledby="release-log-heading"
      >
        <header>
          <div>
            <span className="release-log-label">
              {zh ? '大狗 Office' : 'BigDogOffice'} · {version ? `v${version}` : ''}
            </span>
            <h2 id="release-log-heading">{zh ? '更新日志' : 'What’s new'}</h2>
          </div>
          <DogIllustration scene="welcome" />
          <button
            type="button"
            className="release-log-close"
            aria-label={zh ? '关闭' : 'Close'}
            onClick={close}
          >
            <Dismiss20Regular />
          </button>
        </header>
        <ul>
          {groupVisible && (
            <li className="release-community">
              <div>
                <strong>{zh ? '加入大狗 Office 微信交流群' : 'Join the BigDogOffice WeChat group'}</strong>
                <p>{zh ? '用微信扫一扫，交流办公技巧、反馈问题。' : 'Scan with WeChat to share tips and feedback.'}</p>
                <small>{zh ? '仅在 1.3.6 版展示' : 'Shown in version 1.3.6 only'}</small>
              </div>
              <button type="button" aria-expanded={zoom} onClick={() => setZoom(!zoom)}>
                <img src={groupCode} alt={zh ? '大狗 Office 微信交流群二维码' : 'WeChat group QR code'} />
                <span>{zoom ? (zh ? '收起' : 'Collapse') : (zh ? '放大扫码' : 'Enlarge')}</span>
              </button>
            </li>
          )}
          {releaseHighlights(zh).map(([title, body, changes], index) => {
            const Icon=symbols[index]??Apps20Regular
            return (
            <li key={title}>
              <span>
                <Icon aria-hidden="true" />
              </span>
              <div>
                <strong>{title}</strong>
                <p>{body}</p>
                <details className="release-log-more">
                  <summary>{zh?'展开详情':'Details'} <span>({changes.length})</span></summary>
                  {changes.map(change=><p key={change}>{change}</p>)}
                </details>
              </div>
            </li>
          )})}
        </ul>
        <footer>
          <span>
            {zh ? '可随时在「设置 → 关于」中查看。' : 'Available anytime in Settings → About.'}
          </span>
          <button ref={primary} type="button" className="desk-action" onClick={close}>
            {zh ? '知道了' : 'Got it'}
          </button>
        </footer>
      </div>
    </div>,
    document.body,
  )
}

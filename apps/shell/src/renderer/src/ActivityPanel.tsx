import { useEffect, useId, useRef, useState, type ReactNode } from 'react'
import { createPortal } from 'react-dom'
import {
  ChatMultiple20Regular,
  ClipboardTask20Regular,
  Dismiss20Regular,
} from '@fluentui/react-icons'

export function ActivityIcon({ kind }: { kind: 'messages' | 'records' }) {
  const Icon = kind === 'messages' ? ChatMultiple20Regular : ClipboardTask20Regular
  return <Icon aria-hidden="true" />
}

export function ActivityPanel({
  kind,
  lang,
  title,
  open,
  setOpen,
  status,
  attention,
  unread,
  latest,
  navigation,
  children,
}: {
  kind: 'messages' | 'records'
  lang: string
  title: string
  open: boolean
  setOpen(value: boolean): void
  status?: string
  attention?: boolean
  unread: number
  /** Undefined until the first successful read. Only a higher cursor denotes a new arrival. */
  latest?: number
  navigation?: ReactNode
  children: ReactNode
}) {
  const zh = lang.startsWith('zh')
  const dialog = useRef<HTMLDialogElement>(null)
  const trigger = useRef<HTMLButtonElement>(null)
  const dialogId = useId()
  const previous = useRef<number | undefined>(undefined)
  const [announcement, setAnnouncement] = useState(0)
  const unreadText =
    kind === 'messages'
      ? zh
        ? `${unread} 条未读消息`
        : `${unread} unread messages`
      : zh
        ? `${unread} 条更新`
        : `${unread} unread updates`
  const arrivalText =
    kind === 'messages'
      ? zh
        ? '收到新消息'
        : 'New message'
      : zh
        ? '有新的任务更新'
        : 'New task update'

  useEffect(() => {
    if (latest === undefined) return
    const last = previous.current
    previous.current = Math.max(last ?? latest, latest)
    if (last !== undefined && latest > last && unread && !open && !document.hidden) {
      setAnnouncement(latest)
    }
    if (open || !unread) setAnnouncement(0)
  }, [latest, unread, open])
  useEffect(() => {
    if (!announcement) return
    const timer = setTimeout(() => setAnnouncement(0), 5500)
    return () => clearTimeout(timer)
  }, [announcement])
  useEffect(() => {
    const node = dialog.current
    if (open && node && !node.open) node.showModal()
    else if (!open && node?.open) node.close()
  }, [open])
  const label = [title, unread ? unreadText : '', status].filter(Boolean).join(' · ')
  return (
    <>
      <span className="activity-entry" data-kind={kind}>
        <button
          type="button"
          ref={trigger}
          className="workspace-chat-records-button"
          aria-label={label}
          title={label}
          aria-haspopup="dialog"
          aria-expanded={open}
          aria-controls={dialogId}
          onClick={() => setOpen(true)}
        >
          <ActivityIcon kind={kind} />
          <span className="activity-entry-label">{title}</span>
          {status && (
            <small className={attention ? 'needs-attention' : 'activity-status'}>{status}</small>
          )}
          {unread > 0 && (
            <span className="activity-unread" aria-hidden="true">
              {unread > 99 ? '99+' : unread}
            </span>
          )}
        </button>
        <span role="status" aria-live="polite" aria-atomic="true" className="activity-announcement">
          {!!announcement && !open && unread > 0 && <span key={announcement}>{arrivalText}</span>}
        </span>
      </span>
      {createPortal(
        <dialog
          ref={dialog}
          id={dialogId}
          className="work-records-dialog"
          data-kind={kind}
          aria-labelledby={dialogId + '-title'}
          onCancel={(event) => {
            event.preventDefault()
            setOpen(false)
          }}
          onClose={() => {
            if (dialog.current?.open) return
            setOpen(false)
            if (!document.activeElement || document.activeElement === document.body)
              trigger.current?.focus()
          }}
          onKeyDown={(event) => {
            if (event.key === 'Escape') event.stopPropagation()
          }}
          onClick={(event) => {
            if (event.target === event.currentTarget) setOpen(false)
          }}
        >
          <div className="work-records-content">
            <header>
              <span className="activity-panel-icon">
                <ActivityIcon kind={kind} />
              </span>
              <h2 id={dialogId + '-title'}>{title}</h2>
              <button
                type="button"
                aria-label={zh ? '关闭' + title : 'Close ' + title.toLowerCase()}
                onClick={() => setOpen(false)}
              >
                <Dismiss20Regular aria-hidden="true" />
              </button>
            </header>
            {navigation}
            <div className="work-records-body">{children}</div>
          </div>
        </dialog>,
        document.body,
      )}
    </>
  )
}

export function activityTime(at: number, lang: string) {
  const date = new Date(at)
  return date.toLocaleString(
    lang,
    date.toDateString() === new Date().toDateString()
      ? { hour: '2-digit', minute: '2-digit' }
      : { month: 'short', day: 'numeric' },
  )
}

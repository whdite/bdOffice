import { useCallback, useEffect, useRef, useState } from 'react'
import type { BotApi } from '../../shared/bot-api'
export function BotNotices({
  bot,
  api,
  zh,
  onItem,
}: {
  bot: string
  api: BotApi
  zh: boolean
  onItem: (id: string) => void
}) {
  const [page, setPage] = useState<Awaited<ReturnType<BotApi['notices']>>>(),
    [error, setError] = useState('')
  const [cancelling, setCancelling] = useState<string>()
  const [loading, setLoading] = useState(false)
  const alive = useRef(false),
    sequence = useRef(0)
  const load = useCallback(
    async (before?: number) => {
      const n = ++sequence.current
      setLoading(true)
      setError('')
      try {
        const value = await api.notices(bot, before)
        if (alive.current && n === sequence.current)
          setPage((p) =>
            before && p
              ? {
                  ...value,
                  notices: [
                    ...p.notices,
                    ...value.notices.filter((x) => !p.notices.some((v) => v.id === x.id)),
                  ],
                }
              : value,
          )
      } catch (e) {
        if (alive.current && n === sequence.current)
          setError(e instanceof Error ? e.message : String(e))
      } finally {
        if (alive.current && n === sequence.current) setLoading(false)
      }
    },
    [api, bot],
  )
  useEffect(() => {
    alive.current = true
    void load()
    const off = api.onChanged(() => void load())
    return () => {
      alive.current = false
      off()
    }
  }, [api, load])
  const cancel = async (id: string) => {
    if (cancelling) return
    setCancelling(id)
    try {
      await api.cancelNotification(bot, id)
      if (alive.current) await load()
    } catch {
      if (alive.current) {
        await load()
        setError(
          zh
            ? '此通知已到期或发生变化，请核对最新记录。'
            : 'This notification is due or has changed. Check the latest entry.',
        )
      }
    } finally {
      if (alive.current) setCancelling(undefined)
    }
  }
  const acknowledge = async (id: string) => {
    try {
      await api.readNotice(bot, id)
      if (alive.current) await load()
    } catch (e) {
      if (alive.current) setError(e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <section className="bot-notices" aria-label={zh ? '通知中心' : 'Notification center'}>
      <h2>
        {zh ? '通知' : 'Notifications'}{' '}
        {page && page.unread > 0 && (
          <small>
            {page.unread} {zh ? '条未读' : 'unread'}
          </small>
        )}
      </h2>
      {error && <p role="alert">{error}</p>}
      {page && !page.notices.length && !page.scheduled?.length && (
        <p>{zh ? '暂无通知' : 'No notifications yet'}</p>
      )}
      {!!page?.scheduled?.length && (
        <>
          <h3>{zh ? '即将提醒' : 'Upcoming'}</h3>
          {page.scheduled.map((n) => (
            <article key={n.id} data-scheduled={n.id}>
              <div>
                <strong>{n.title}</strong>
                <small>{new Date(n.dueAt).toLocaleString(zh ? 'zh-CN' : undefined)}</small>
              </div>
              {n.body && n.body !== n.title && <p>{n.body}</p>}
              <div className="bot-actions">
                <button disabled={!!cancelling} onClick={() => void cancel(n.id)}>
                  {zh ? '取消通知' : 'Cancel notification'}
                </button>
                {n.itemId && (
                  <button onClick={() => onItem(n.itemId!)}>{zh ? '查看待办' : 'Open task'}</button>
                )}
              </div>
            </article>
          ))}
          {!!page.notices.length && <h3>{zh ? '已送达' : 'Delivered'}</h3>}
        </>
      )}
      {page?.notices.map((n) => (
        <article key={n.id} className={n.read ? 'notice-read' : 'notice-unread'} data-notice={n.id}>
          <div>
            <strong>{n.title}</strong>
            <small>{new Date(n.dueAt).toLocaleString(zh ? 'zh-CN' : undefined)}</small>
          </div>
          {n.body && n.body !== n.title && <p>{n.body}</p>}
          <div className="bot-actions">
            {!n.read && (
              <button onClick={() => void acknowledge(n.id)}>
                {zh ? '标为已读' : 'Mark read'}
              </button>
            )}
            {n.itemId && (
              <button
                onClick={() => {
                  if (!n.read) void acknowledge(n.id)
                  onItem(n.itemId!)
                }}
              >
                {zh ? '查看待办' : 'Open task'}
              </button>
            )}
          </div>
        </article>
      ))}
      {page?.nextBefore && (
        <button disabled={loading} onClick={() => void load(page.nextBefore!)}>
          {zh ? '更早通知' : 'Earlier notifications'}
        </button>
      )}
    </section>
  )
}

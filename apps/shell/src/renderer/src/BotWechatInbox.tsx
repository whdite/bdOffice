import { useCallback, useEffect, useRef, useState, type FormEvent } from 'react'
import type { BotApi } from '../../shared/bot-api'
import {
  wechatCoverageText,
  type WechatObservation,
  type WechatQuery,
} from '../../shared/wechat-observations'

export function BotWechatInbox({
  api,
  bot,
  zh,
  onSettings,
  onItem,
}: {
  api: BotApi
  bot: string
  zh: boolean
  onSettings: () => void
  onItem: (id: string) => void
}) {
  const [data, setData] = useState<WechatObservation>()
  const [search, setSearch] = useState(''),
    [chat, setChat] = useState(''),
    [account, setAccount] = useState('')
  const [busy, setBusy] = useState(false),
    [error, setError] = useState('')
  const [capturing, setCapturing] = useState<number>()
  const version = useRef(0),
    applied = useRef<WechatQuery>({})
  const mounted = useRef(false)
  const paged = useRef(false),
    foregroundRead = useRef(false)
  const read = useCallback(
    async (query: WechatQuery, older = false, background = false) => {
      if (background && (paged.current || foregroundRead.current)) return
      const seq = ++version.current
      if (!background) {
        foregroundRead.current = true
        setBusy(true)
        setError('')
        if (!older) setData(undefined)
      }
      try {
        const result = await api.wechat(bot, query)
        if (!mounted.current || seq !== version.current) return
        if (older) {
          paged.current = true
          setData((prev) =>
            prev
              ? {
                  ...prev,
                  retainedCount: result.retainedCount,
                  inbox: {
                    messages: [...prev.inbox.messages, ...result.inbox.messages],
                    nextBefore: result.inbox.nextBefore,
                  },
                }
              : result,
          )
        } else {
          paged.current = false
          applied.current = query
          setData(result)
        }
      } catch (cause) {
        if (mounted.current && seq === version.current)
          setError(cause instanceof Error ? cause.message : String(cause))
      } finally {
        if (mounted.current && seq === version.current) {
          foregroundRead.current = false
          setBusy(false)
        }
      }
    },
    [api, bot],
  )
  useEffect(() => {
    mounted.current = true
    paged.current = false
    void read({})
    let timer: ReturnType<typeof setTimeout>
    const off = api.onChanged(() => {
      clearTimeout(timer)
      timer = setTimeout(() => void read(applied.current, false, true), 240)
    })
    return () => {
      mounted.current = false
      clearTimeout(timer)
      off()
    }
  }, [api, read])
  const submit = (event: FormEvent) => {
    event.preventDefault()
    void read({
      ...(search.trim() ? { query: search.trim() } : {}),
      ...(chat.trim() ? { conversation: chat.trim() } : {}),
      ...(account.trim() ? { account: account.trim() } : {}),
    })
  }
  const capture = async (sequence: number) => {
    if (capturing !== undefined) return
    setError('')
    setCapturing(sequence)
    try {
      const item = await api.captureWechat(bot, sequence)
      if (mounted.current) onItem(item.id)
    } catch {
      if (mounted.current)
        setError(
          zh
            ? '无法关联这条收件，请刷新后再试。'
            : 'Could not link this message. Refresh and try again.',
        )
    } finally {
      if (mounted.current) setCapturing(undefined)
    }
  }
  const localTime = (stamp: number) => new Date(stamp).toLocaleString(zh ? 'zh-CN' : undefined)
  return (
    <section className="bot-wechat" aria-label={zh ? '微信收件' : 'WeChat inbox'}>
      <header>
        <h2>{zh ? '微信收件' : 'WeChat inbox'}</h2>
        <button type="button" onClick={onSettings}>
          {zh ? '管理桥接账号' : 'Manage bridge accounts'}
        </button>
        <button type="button" disabled={busy} onClick={() => void read(applied.current)}>
          {zh ? '刷新' : 'Refresh'}
        </button>
      </header>
      {data && (
        <p className="bot-wechat-status" role="status">
          {wechatCoverageText(data, zh)}
        </p>
      )}
      <form onSubmit={submit} className="bot-wechat-filter">
        <input
          aria-label={zh ? '关键词' : 'Keyword'}
          placeholder={zh ? '搜索消息或附件' : 'Search messages or attachments'}
          value={search}
          maxLength={200}
          onChange={(e) => setSearch(e.target.value)}
        />
        <input
          aria-label={zh ? '会话' : 'Conversation'}
          placeholder={zh ? '会话（可选）' : 'Conversation (optional)'}
          value={chat}
          maxLength={300}
          onChange={(e) => setChat(e.target.value)}
        />
        <input
          aria-label={zh ? '账号' : 'Account'}
          placeholder={zh ? '账号 ID（可选）' : 'Account ID (optional)'}
          value={account}
          maxLength={300}
          onChange={(e) => setAccount(e.target.value)}
        />
        <button disabled={busy}>{zh ? '查询' : 'Search'}</button>
      </form>
      {error && <p role="alert">{error}</p>}
      {busy && !data && <p role="status">{zh ? '正在核对本机来源…' : 'Checking local sources…'}</p>}
      {data && (
        <>
          {data.visible.length > 0 && (
            <section>
              <h3>{zh ? '桌面当前可见' : 'Currently visible on desktop'}</h3>
              {data.visible.map((row, i) => (
                <article key={i}>
                  <small>
                    {row.window} · {row.conversation}
                    {row.method === 'ocr' ? (zh ? ' · 本机文字识别' : ' · Local OCR') : ''}
                  </small>
                  <p>
                    {row.text}
                    {row.truncated ? '…' : ''}
                  </p>
                </article>
              ))}
            </section>
          )}
          <section>
            <h3>{zh ? '本地已接收' : 'Received locally'}</h3>
            {data.lastReceivedAt !== null && (
              <small>
                {zh ? '最后收件 ' : 'Last received '}
                {localTime(data.lastReceivedAt)}
              </small>
            )}
            {data.inbox.messages.map((row) => (
              <article key={row.sequence}>
                <small>
                  {[
                    row.observedBy
                      ? row.observedBy === 'ocr'
                        ? zh
                          ? '本机文字识别'
                          : 'Local OCR'
                        : zh
                          ? '微信桌面'
                          : 'WeChat desktop'
                      : row.account,
                    row.conversationName || row.conversation,
                    row.senderName || row.sender,
                  ]
                    .filter(Boolean)
                    .join(' · ')}{' '}
                  · {zh ? '收件 ' : 'Received '}
                  {localTime(row.receivedAt)}
                </small>
                <p>
                  {row.text}
                  {row.truncated ? '…' : ''}
                </p>
                {row.attachments.map((name, i) => (
                  <small key={i}>{name} </small>
                ))}
                <div className="bot-actions">
                  <button
                    type="button"
                    disabled={capturing !== undefined}
                    onClick={() => (row.itemId ? onItem(row.itemId) : void capture(row.sequence))}
                  >
                    {row.itemId
                      ? zh
                        ? '查看待办'
                        : 'Open task'
                      : capturing === row.sequence
                        ? zh
                          ? '正在关联…'
                          : 'Linking…'
                        : zh
                          ? '转为待办'
                          : 'Create task'}
                  </button>
                </div>
              </article>
            ))}
            {!data.inbox.messages.length && (
              <p>{zh ? '当前条件下没有托管收件。' : 'No received messages match this query.'}</p>
            )}
            {data.inbox.nextBefore !== null && (
              <button
                disabled={busy}
                onClick={() =>
                  void read({ ...applied.current, before: data.inbox.nextBefore! }, true)
                }
              >
                {zh ? '更早收件' : 'Earlier messages'}
              </button>
            )}
          </section>
        </>
      )}
    </section>
  )
}

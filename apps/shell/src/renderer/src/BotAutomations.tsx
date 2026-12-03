import { useState } from 'react'
import type { BotHome, BotRuleSpec } from '../../shared/bot-api'

export function BotAutomations({
  home,
  zh,
  busy,
  perform,
}: {
  home: BotHome
  zh: boolean
  busy: boolean
  perform(fn: () => Promise<unknown>): Promise<void>
}) {
  const [kind, setKind] = useState<'daily' | 'wechat'>('daily')
  const [title, setTitle] = useState(''),
    [time, setTime] = useState('09:00'),
    [keyword, setKeyword] = useState('')
  const [account, setAccount] = useState(''),
    [chat, setChat] = useState('')
  const api = window.bigDogBot!
  return (
    <section className="bot-profile bot-automations">
      <h2>{zh ? '自动任务' : 'Automations'}</h2>
      {home.rules.map((rule) => (
        <article className="bot-item" key={rule.id}>
          <strong>{rule.title}</strong>
          <small>
            {rule.kind === 'daily' ? rule.time : rule.keyword}
            {rule.nextAt ? ' · ' + new Date(rule.nextAt).toLocaleString() : ''} ·{' '}
            {rule.active ? (zh ? '已启用' : 'Active') : zh ? '已暂停' : 'Paused'}
          </small>
          <div className="bot-actions">
            <button
              disabled={busy}
              onClick={() =>
                void perform(() =>
                  api.controlRule(
                    home.id,
                    rule.id,
                    rule.revision,
                    rule.active ? 'pause' : 'resume',
                  ),
                )
              }
            >
              {rule.active ? (zh ? '暂停' : 'Pause') : zh ? '恢复' : 'Resume'}
            </button>
            <button
              disabled={busy}
              onClick={() =>
                void perform(() => api.controlRule(home.id, rule.id, rule.revision, 'remove'))
              }
            >
              {zh ? '移除' : 'Remove'}
            </button>
          </div>
        </article>
      ))}
      <form
        className="bot-form"
        onSubmit={(e) => {
          e.preventDefault()
          const rule: BotRuleSpec =
            kind === 'daily'
              ? { kind, title, time }
              : { kind, title, keyword, account, conversation: chat }
          void perform(async () => {
            await api.addRule(home.id, crypto.randomUUID(), rule)
            setTitle('')
          })
        }}
      >
        <label>
          {zh ? '触发方式' : 'Trigger'}
          <select value={kind} onChange={(e) => setKind(e.target.value as typeof kind)}>
            <option value="daily">{zh ? '每日汇总待办' : 'Daily task digest'}</option>
            <option value="wechat">{zh ? '微信关键词建待办' : 'WeChat keyword to task'}</option>
          </select>
        </label>
        <label>
          {zh ? '任务名称' : 'Automation name'}
          <input
            value={title}
            required
            maxLength={180}
            onChange={(e) => setTitle(e.target.value)}
          />
        </label>
        {kind === 'daily' ? (
          <label>
            {zh ? '本机时间' : 'Local time'}
            <input type="time" required value={time} onChange={(e) => setTime(e.target.value)} />
          </label>
        ) : (
          <>
            <label>
              {zh ? '关键词' : 'Keyword'}
              <input
                value={keyword}
                required
                maxLength={150}
                onChange={(e) => setKeyword(e.target.value)}
              />
            </label>
            <label>
              {zh ? '限定账号 ID（可选）' : 'Account ID (optional)'}
              <input maxLength={300} value={account} onChange={(e) => setAccount(e.target.value)} />
            </label>
            <label>
              {zh ? '限定会话 ID（可选）' : 'Conversation ID (optional)'}
              <input maxLength={300} value={chat} onChange={(e) => setChat(e.target.value)} />
            </label>
          </>
        )}
        <button disabled={busy || !title.trim()}>{zh ? '添加自动任务' : 'Add automation'}</button>
      </form>
    </section>
  )
}

import { useEffect, useState } from 'react'
import { AI_PROVIDERS } from '@genoffice/ai-provider/browser'
import {
  MODEL_USAGE_DAYS,
  type LocalUsageSummary,
  type ModelUsageRow,
} from '../../../shared/model-usage'
import type { RuntimeUsageWindow } from '../../../shared/runtime-provider-api'

const providerLabel = (id: string) =>
  id === 'codex'
    ? 'Codex'
    : id === 'claude'
      ? 'Claude'
      : (AI_PROVIDERS.find((p) => p.id === id)?.label ?? id)

export function ModelUsagePanel({
  source,
  lang,
}: {
  source: ModelUsageRow['source'] | 'mcp'
  lang: string
}) {
  const zh = lang.startsWith('zh'),
    number = new Intl.NumberFormat(lang)
  const [data, setData] = useState<LocalUsageSummary | null>(null)
  const [failed, setFailed] = useState(false)
  const [retry, setRetry] = useState(0)
  useEffect(() => {
    let active = true,
      sequence = 0
    const refresh = async () => {
      const id = ++sequence
      try {
        const snapshot = await window.aiOffice.getLocalUsage()
        if (active && id === sequence) {
          setData(snapshot)
          setFailed(false)
        }
      } catch {
        if (active && id === sequence) setFailed(true)
      }
    }
    const unsubscribe = window.aiOffice.onLocalUsageChanged?.(() => void refresh())
    void refresh()
    return () => {
      active = false
      unsubscribe?.()
    }
  }, [retry])

  const isMcp = source === 'mcp'
  const models = data?.models.filter((r) => r.source === source) ?? []
  const rows = isMcp
    ? (data?.externalTools ?? []).map((r) => ({
        key: r.client,
        label: r.client || (zh ? '未标识的助手' : 'Unknown client'),
        calls: r.calls,
        first: r.calls - r.failures,
        second: r.failures,
      }))
    : models.map((r) => ({
        key: JSON.stringify([r.provider, r.model]),
        label: [providerLabel(r.provider), r.model].filter(Boolean).join(' · '),
        calls: r.calls,
        first: r.inputTokens,
        second: r.outputTokens,
      }))
  const calls = rows.reduce((n, r) => n + r.calls, 0)
  const reported = models.reduce((n, r) => n + r.reported, 0)
  const format = (n: number | null) => (n === null ? '—' : number.format(n))
  const total = (field: 'first' | 'second') => {
    const counts = rows.map((r) => r[field]).filter((n): n is number => n !== null)
    return format(counts.length ? counts.reduce((a, b) => a + b, 0) : null)
  }
  const titles = zh
    ? { api: '本机对话 API 用量', account: '本机外部 Agent 用量', mcp: '外部助手 MCP 调用' }
    : {
        api: 'Local chat API usage',
        account: 'Local external agent usage',
        mcp: 'External assistant MCP calls',
      }
  const headers = isMcp
    ? zh
      ? ['助手', '调用次数', '成功', '失败']
      : ['Client', 'Calls', 'Successful', 'Failed']
    : zh
      ? ['模型', '调用次数', '输入 Token', '输出 Token']
      : ['Model', 'Calls', 'Input tokens', 'Output tokens']
  let content
  if (failed)
    content = (
      <p role="status">
        {zh ? '用量记录读取失败。' : 'Could not read usage.'}{' '}
        <button type="button" className="set-btn" onClick={() => setRetry((n) => n + 1)}>
          {zh ? '重试' : 'Retry'}
        </button>
      </p>
    )
  else if (!data) content = <p role="status">{zh ? '正在读取用量…' : 'Loading usage…'}</p>
  else if (!calls)
    content = (
      <p>
        {isMcp
          ? zh
            ? '暂无外部助手通过本机 MCP 执行工具的记录。'
            : 'No tool calls through the local MCP server yet.'
          : zh
            ? '暂无本机调用记录。从本版起，完成对话后在此统计。'
            : 'No local calls recorded yet. Tracking starts with calls made in this version.'}
      </p>
    )
  else
    content = (
      <>
        <dl>
          {[format(calls), total('first'), total('second')].map((value, i) => (
            <div key={headers[i + 1]}>
              <dt>{headers[i + 1]}</dt>
              <dd>{value}</dd>
            </div>
          ))}
        </dl>
        {!isMcp && reported < calls && (
          <p>
            {zh
              ? `其中 ${number.format(reported)} 次有 Token 回执。`
              : `Token counts reported for ${number.format(reported)} calls.`}
          </p>
        )}
        <details>
          <summary>
            {isMcp ? (zh ? '按助手查看' : 'View by client') : zh ? '按模型查看' : 'View by model'}
          </summary>
          <div className="set-usage-table">
            <table>
              <thead>
                <tr>
                  {headers.map((h) => (
                    <th scope="col" key={h}>
                      {h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rows.map((row) => (
                  <tr key={row.key}>
                    <th scope="row">{row.label}</th>
                    <td>{format(row.calls)}</td>
                    <td>{format(row.first)}</td>
                    <td>{format(row.second)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </details>
      </>
    )
  return (
    <section className="set-model-usage" aria-label={titles[source]}>
      <header>
        <h4>{titles[source]}</h4>
        <small>{zh ? `近 ${MODEL_USAGE_DAYS} 天` : `Last ${MODEL_USAGE_DAYS} days`}</small>
      </header>
      {content}
    </section>
  )
}

export function AccountLimits({ limits, lang }: { limits: RuntimeUsageWindow[]; lang: string }) {
  const zh = lang.startsWith('zh')
  return (
    <div className="set-account-quota" aria-label={zh ? '订阅额度' : 'Subscription limits'}>
      {!limits.length && (
        <small>
          {zh
            ? '服务商暂未提供订阅额度。'
            : 'Subscription limits are unavailable from the provider.'}
        </small>
      )}
      {limits.map((w) => {
        const minutes = w.durationMinutes
        const label = !minutes
          ? w.window === 'primary'
            ? zh
              ? '主要额度'
              : 'Primary limit'
            : zh
              ? '次要额度'
              : 'Secondary limit'
          : minutes % 1440 === 0
            ? zh
              ? `${minutes / 1440} 天额度`
              : `${minutes / 1440}-day limit`
            : minutes % 60 === 0
              ? zh
                ? `${minutes / 60} 小时额度`
                : `${minutes / 60}-hour limit`
              : zh
                ? `${minutes} 分钟额度`
                : `${minutes}-minute limit`
        return (
          <div key={JSON.stringify([w.bucket, w.window])}>
            <span>{w.bucket ? w.bucket + ' · ' + label : label}</span>
            <progress max={100} value={w.usedPercent} aria-label={label} />
            <strong>{zh ? `已用 ${w.usedPercent}%` : `${w.usedPercent}% used`}</strong>
            {w.resetsAt && (
              <small>
                {zh ? '重置 ' : 'Resets '}
                {new Date(w.resetsAt).toLocaleString(lang, {
                  month: 'short',
                  day: 'numeric',
                  hour: '2-digit',
                  minute: '2-digit',
                })}
              </small>
            )}
          </div>
        )
      })}
    </div>
  )
}

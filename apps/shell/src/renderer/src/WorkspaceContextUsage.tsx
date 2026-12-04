import { formatTokenCount } from '@genoffice/ui'
import type { AgentContextUsage } from '@genoffice/agent-core'

function byteSize(bytes: number, lang: string): string {
  if (bytes < 1024) return `${bytes} B`
  const mib = bytes >= 1024 * 1024
  const value = bytes / (mib ? 1024 * 1024 : 1024)
  return `${value.toLocaleString(lang, { maximumFractionDigits: 1 })} ${mib ? 'MiB' : 'KiB'}`
}

export function WorkspaceContextCounter({
  usage,
  lastInputTokens,
  lang,
}: {
  usage: AgentContextUsage
  lastInputTokens?: number
  lang: string
}) {
  const zh = lang.startsWith('zh')
  const size = byteSize(usage.historyBytes, lang)
  const label = zh ? `上下文 ${size}` : `Context ${size}`
  const details = [
    zh
      ? `当前工作历史共 ${usage.messageCount} 条，约 ${size}。`
      : `Working history contains ${usage.messageCount} messages, about ${size}.`,
  ]
  if (usage.compactAtBytes !== undefined) {
    const threshold = byteSize(usage.compactAtBytes, lang)
    details.push(
      zh
        ? `历史大小的自动压缩阈值为 ${threshold}。`
        : `The history compaction threshold is ${threshold}.`,
    )
  }
  if (lastInputTokens !== undefined) {
    const tokens = lastInputTokens.toLocaleString(lang)
    details.push(
      zh
        ? `模型最近上报的请求输入为 ${tokens} Token，包含系统提示和工具定义。`
        : `The last reported model input was ${tokens} tokens, including system instructions and tools.`,
    )
  }
  return (
    <span
      className="workspace-context-usage"
      role="group"
      aria-label={details.join(' ')}
      title={details.join(' ')}
    >
      <span>{label}</span>
      {lastInputTokens !== undefined && (
        <span>
          {zh ? '最近输入' : 'Last input'} {formatTokenCount(lastInputTokens)} Token
        </span>
      )}
    </span>
  )
}

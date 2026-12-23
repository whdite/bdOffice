import { WorkspaceMarkdown } from './WorkspaceMarkdown'

/** Extract a short lead locally. Never truncate the stored answer or re-request it. */
export function replyPreview(value: string) {
  const plain = value
    .replace(/!?\[([^\]]+)\]\([^)]+\)/g, '$1')
    .replace(/^\s*(?:#{1,6}|[-*>])\s+/gm, '')
    .replace(/\x60+|\*\*|__/g, '')
    .trim()
  const lead =
    plain
      .split(/\n\s*\n/, 1)[0]
      ?.replace(/\s+/g, ' ')
      .trim() || ''
  if (lead.length >= 12 && lead.length <= 120) return lead
  const excerpt = Array.from(plain.replace(/\s+/g, ' ').slice(0, 240)).slice(0, 120).join('')
  const sentence = excerpt.match(/^.{12,}?[。！？]|^.{12,}?[.!?](?=\s|$)/u)?.[0]
  if (sentence) return sentence
  return excerpt + (plain.length > excerpt.length ? '…' : '')
}

export function WorkspaceReply({
  value,
  zh = true,
  streaming = false,
}: {
  value: string
  zh?: boolean
  showFull?: boolean
  expandRequest?: number
  streaming?: boolean
}) {
  return (
    <div className={`agent-reply${streaming ? ' is-streaming' : ''}`}>
      <WorkspaceMarkdown value={value} zh={zh} />
      {streaming && <span className="agent-stream-caret" aria-hidden="true" />}
    </div>
  )
}

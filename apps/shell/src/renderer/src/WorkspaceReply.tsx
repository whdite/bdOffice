import { useId, useState } from 'react'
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
  zh,
  showFull = false,
}: {
  value: string
  zh: boolean
  showFull?: boolean
}) {
  const [expanded, setExpanded] = useState(false)
  const id = useId()
  if (showFull || (value.length <= 260 && value.split('\n').length <= 6))
    return <WorkspaceMarkdown value={value} />
  return (
    <div className="agent-reply">
      <div id={id}>
        {expanded ? <WorkspaceMarkdown value={value} /> : <span>{replyPreview(value)}</span>}
      </div>
      <button
        type="button"
        aria-controls={id}
        aria-expanded={expanded}
        onClick={() => setExpanded(!expanded)}
      >
        {expanded ? (zh ? '收起全文' : 'Collapse') : zh ? '展开全文' : 'Show full answer'}
      </button>
    </div>
  )
}

import { useMemo, useState } from 'react'
import { Marked, Renderer } from 'marked'
import { MATH, typeset } from '@genoffice/ui/markdown-math'
import { followFileCitation, parseFileNavHref } from '@genoffice/ui/file-nav'
import type { Tokens } from 'marked'

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
}

function safeLink(value: string): string | null {
  const href = String(value ?? '').trim()
  if (!href) return null
  // Keep normal web links and the internal citation schemes used by the
  // Office editors. Everything else (notably javascript: and data:text) is
  // rendered as plain text instead of becoming an active link.
  if (/^(?:https?:|mailto:|#|\/|\.\.?\/|(?:docnav|mdnav):)/iu.test(href)) return href
  return null
}

function safeImage(value: string): string | null {
  const href = String(value ?? '').trim()
  return /^(?:https?:|data:image\/(?:png|jpeg|gif|webp);base64,)/iu.test(href) ? href : null
}

const inlineMath = new RegExp(`^(?:${MATH})`)
const parser = new Marked({
  extensions: [
    {
      name: 'officeMathBlock',
      level: 'block',
      start: (src) => src.search(/(?:^|\n)[ \t]*(?:\$\$|\\\[)/),
      tokenizer(src) {
        const m = /^[ \t]*(\$\$|\\\[)([\s\S]{1,16000}?)(\$\$|\\\])[ \t]*(?:\n|$)/.exec(src)
        if (!m || (m[1] === '$$' ? m[3] !== '$$' : m[3] !== '\\]')) return
        return { type: 'officeMathBlock', raw: m[0], text: m[2]!.trim() }
      },
      renderer(token) {
        const html = token.text && typeset(token.text, true)
        return html
          ? `<div class="ai-md-math-display">${html}</div>`
          : `<p>${escapeHtml(token.raw)}</p>`
      },
    },
    {
      name: 'officeMath',
      level: 'inline',
      start: (src) => src.search(/\$|\\[([]/),
      tokenizer(src, tokens) {
        if (src[0] !== '$' && src[0] !== '\\') return
        const raw = inlineMath.exec(src)?.[0]
        if (!raw || raw === '\\$' || raw === '\\\\') return
        const one = raw.startsWith('$') && !raw.startsWith('$$')
        if (one && /\w$/.test(tokens.at(-1)?.raw ?? '')) return
        const width = one ? 1 : 2
        return {
          type: 'officeMath',
          raw,
          text: raw.slice(width, -width),
          display: raw.startsWith('$$') || raw.startsWith('\\['),
        }
      },
      renderer(token) {
        const html = token.text.trim() && typeset(token.text, token.display)
        return html
          ? `<span class="ai-md-math${token.display ? ' ai-md-math-display' : ''}">${html}</span>`
          : escapeHtml(token.raw)
      },
    },
  ],
})

function renderMarkdown(value: string, allowImages: boolean, citations: boolean): string {
  const renderer = new Renderer()
  // Marked deliberately leaves raw HTML enabled for compatibility. Agent
  // output is untrusted, so emit raw HTML as escaped text and constrain links
  // and images to known-safe schemes.
  renderer.html = ({ text }: Tokens.HTML | Tokens.Tag): string => escapeHtml(text)
  renderer.link = function ({ href, title, tokens }: Tokens.Link): string {
    const label = this.parser.parseInline(tokens)
    if (citations && parseFileNavHref(href)) {
      return `<button type="button" class="workspace-file-citation" data-file-cite="${escapeHtml(href)}">${label}</button>`
    }
    const safe = safeLink(href)
    if (!safe) return label
    const titleAttr = title ? ` title="${escapeHtml(title)}"` : ''
    return `<a href="${escapeHtml(safe)}" target="_blank" rel="noreferrer"${titleAttr}>${label}</a>`
  }
  renderer.image = ({ href, title, text }: Tokens.Image): string => {
    if (!allowImages) return escapeHtml(text)
    const safe = safeImage(href)
    if (!safe) return escapeHtml(text)
    const titleAttr = title ? ` title="${escapeHtml(title)}"` : ''
    return `<img src="${escapeHtml(safe)}" alt="${escapeHtml(text)}" loading="lazy"${titleAttr}>`
  }
  const html = parser.parse(value, {
    gfm: true,
    breaks: true,
    async: false,
    renderer,
  })
  return String(html)
}

// KaTeX exposes the same expression as visual HTML and accessible MathML.
// Keep the rich selection for Office, but emit only one TeX source in plain text.
function copyMathSelection(event: React.ClipboardEvent<HTMLDivElement>) {
  const root = event.currentTarget
  const selection = root.ownerDocument.getSelection()
  if (!selection?.rangeCount || selection.isCollapsed || !event.clipboardData) return
  const range = selection.getRangeAt(0).cloneRange()
  if (!root.contains(range.commonAncestorContainer) || !root.querySelector('.katex')) return

  const mathAt = (node: Node) =>
    (node instanceof Element ? node : node.parentElement)?.closest(
      '.ai-md-math, .ai-md-math-display',
    )
  const start = mathAt(range.startContainer)
  const end = mathAt(range.endContainer)
  if (start) range.setStartBefore(start)
  if (end) range.setEndAfter(end)

  const fragment = root.ownerDocument.createElement('div')
  fragment.append(range.cloneContents())
  const formulas = fragment.querySelectorAll('.katex')
  if (!formulas.length) return
  const html = fragment.innerHTML
  for (const formula of formulas) {
    const source = formula.querySelector('annotation[encoding="application/x-tex"]')?.textContent
    if (!source) return
    const marker = formula.closest('.katex-display') ? '$$' : '$'
    formula.replaceWith(marker + source + marker)
  }
  for (const line of fragment.querySelectorAll('br')) line.replaceWith('\n')
  for (const block of fragment.querySelectorAll(
    'p, li, tr, pre, blockquote, h1, h2, h3, h4, h5, h6, div.ai-md-math-display',
  )) {
    // Marked normally provides line breaks between block elements.
    if (block.nextSibling && !block.nextSibling.textContent?.startsWith('\n')) block.after('\n')
  }
  event.clipboardData.setData('text/html', html)
  event.clipboardData.setData('text/plain', fragment.textContent ?? '')
  event.preventDefault()
}

export function WorkspaceMarkdown({
  value,
  allowImages = true,
  zh = true,
  citations = true,
}: {
  zh?: boolean
  citations?: boolean
  value: string
  allowImages?: boolean
}) {
  const html = useMemo(
    () => renderMarkdown(value, allowImages, citations),
    [value, allowImages, citations],
  )
  const [notice, setNotice] = useState<string | null>(null)
  return (
    <>
      <div
        className="workspace-chat-markdown"
        onCopy={copyMathSelection}
        onClick={(event) => {
          const button = (event.target as Element).closest<HTMLButtonElement>(
            'button[data-file-cite]',
          )
          const target = parseFileNavHref(button?.dataset.fileCite ?? '')
          if (!target) return
          event.preventDefault()
          event.stopPropagation()
          void followFileCitation(
            (path, options) => window.aiOffice.openPath(path, options),
            target,
            zh,
          ).then(setNotice)
        }}
        dangerouslySetInnerHTML={{ __html: html }}
      />
      {notice && (
        <span className="workspace-file-notice" role="status">
          {notice}
        </span>
      )}
    </>
  )
}

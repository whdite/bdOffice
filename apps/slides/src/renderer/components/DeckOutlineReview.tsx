import { useCallback, useEffect, useRef, useState } from 'react'
import {
  OUTLINE_BRIEF_LIMIT,
  OUTLINE_PAGE_LIMIT,
  OUTLINE_TITLE_LIMIT,
  validateContentOutline,
  type ContentOutlinePage,
  type DeckOutlineDraft,
  type DeckOutlineReview,
} from '../ai/deck-creation'
import {
  creationCopy,
  outlineEditorCopy,
  templateLayerCopy,
  visualTemplateName,
} from '../creation-copy'
import { useI18n } from '../i18n/locale'
import { useModalDialog } from './modal-dialog'

/** One pending user-owned outline checkpoint per open document. Abort/close
 * settles the promise without committing a plan or touching the deck. */
export function useDeckOutlineReview() {
  const [draft, setDraft] = useState<DeckOutlineDraft | null>(null)
  const pending = useRef<((result: DeckOutlineReview, clear?: boolean) => void) | null>(null)
  const cancel = useCallback(() => pending.current?.({ approved: false }), [])
  const request = useCallback(
    (next: DeckOutlineDraft, signal?: AbortSignal): Promise<DeckOutlineReview> => {
      if (signal?.aborted) return Promise.resolve({ approved: false })
      pending.current?.({ approved: false })
      return new Promise((resolve) => {
        const abort = () => finish({ approved: false })
        const finish = (result: DeckOutlineReview, clear = true) => {
          if (pending.current !== finish) return
          pending.current = null
          signal?.removeEventListener('abort', abort)
          if (clear) setDraft(null)
          resolve(result)
        }
        pending.current = finish
        setDraft(next)
        signal?.addEventListener('abort', abort, { once: true })
        if (signal?.aborted) abort()
      })
    },
    [],
  )
  const approve = useCallback((pages: ContentOutlinePage[]) => {
    const valid = validateContentOutline(pages)
    if (valid) pending.current?.({ approved: true, pages: valid })
  }, [])
  useEffect(() => () => pending.current?.({ approved: false }, false), [])
  return { draft, request, cancel, approve }
}

type OutlineRow = ContentOutlinePage & { key: number }

export function DeckOutlineReviewDialog({
  draft,
  onApprove,
  onCancel,
}: {
  draft: DeckOutlineDraft
  onApprove: (pages: ContentOutlinePage[]) => void
  onCancel: () => void
}) {
  const { lang } = useI18n()
  const c = creationCopy(lang),
    layers = templateLayerCopy(lang),
    editor = outlineEditorCopy(lang)
  const { titleId, dialogProps } = useModalDialog(onCancel)
  const sequence = useRef(draft.pages.length)
  const [pages, setPages] = useState<OutlineRow[]>(() =>
    draft.pages.map((page, key) => ({ ...page, key })),
  )
  const [selectedKey, setSelectedKey] = useState(0)
  const [dragTarget, setDragTarget] = useState<number | null>(null)
  const draggedKey = useRef<number | null>(null)
  const titleInput = useRef<HTMLInputElement>(null)
  const focusNew = useRef(false)
  const chosen = pages.find((p) => p.key === selectedKey) ?? pages[0]
  const index = pages.findIndex((p) => p.key === chosen?.key)
  const valid = validateContentOutline(pages)
  const isValid = (p: OutlineRow) => !!validateContentOutline([p])
  useEffect(() => {
    if (focusNew.current) {
      focusNew.current = false
      titleInput.current?.focus()
    }
  }, [selectedKey])
  const edit = (field: 'title' | 'brief', value: string) =>
    setPages((prev) => prev.map((p) => (p.key === chosen?.key ? { ...p, [field]: value } : p)))
  const move = (key: number, delta: number) =>
    setPages((prev) => {
      const i = prev.findIndex((p) => p.key === key),
        to = i + delta
      if (i < 0 || to < 0 || to >= prev.length) return prev
      const next = [...prev]
      ;[next[i], next[to]] = [next[to]!, next[i]!]
      return next
    })
  const reorder = (from: number, to: number) =>
    setPages((prev) => {
      const old = prev.findIndex((p) => p.key === from),
        target = prev.findIndex((p) => p.key === to)
      if (old < 0 || target < 0 || old === target) return prev
      const next = [...prev]
      const [item] = next.splice(old, 1)
      next.splice(target, 0, item!)
      return next
    })
  const add = (duplicate = false) => {
    if (pages.length >= OUTLINE_PAGE_LIMIT) return
    const key = sequence.current++
    const row: OutlineRow = duplicate && chosen ? { ...chosen, key } : { key, title: '', brief: '' }
    setPages((prev) => {
      const next = [...prev]
      const i = next.findIndex((p) => p.key === chosen?.key)
      next.splice(i < 0 ? next.length : i + 1, 0, row)
      return next
    })
    focusNew.current = true
    setSelectedKey(key)
  }
  const remove = () => {
    if (!chosen || pages.length <= 1) return
    const next = pages.filter((p) => p.key !== chosen.key)
    setPages(next)
    setSelectedKey(next[Math.min(index, next.length - 1)]!.key)
  }
  const templateRefs = draft.templateReferences?.length
    ? draft.templateReferences
    : [
        draft.baseTemplate && { ...draft.baseTemplate, layer: 'base' as const },
        draft.visualStyle && { ...draft.visualStyle, layer: 'style' as const },
        draft.designTemplate && { ...draft.designTemplate, layer: 'design' as const },
      ].filter(Boolean)
  return (
    <div className="modal-backdrop ppt-creation-backdrop">
      <div className="modal ppt-outline-dialog ppt-outline-workbench" {...dialogProps}>
        <header className="ppt-creation-header">
          <div>
            <div className="ppt-creation-kicker">{c.outlineKicker}</div>
            <h2 id={titleId}>{c.outlineTitle}</h2>
            <p>{c.outlineIntro}</p>
          </div>
          <button className="ppt-creation-close" aria-label={c.cancel} onClick={onCancel}>
            ×
          </button>
        </header>
        <div className="ppt-outline-workbench-meta">
          <strong title={draft.topic}>{draft.topic}</strong>
          <div className="ppt-outline-reference-line">
            {templateRefs.length ? (
              templateRefs.map(
                (ref) =>
                  ref && (
                    <span key={ref.id} className="ppt-creation-pill" title={ref.name}>
                      {layers[ref.layer]} ·{' '}
                      {visualTemplateName(ref.id, lang, ref.nameZh ?? ref.name)}
                    </span>
                  ),
              )
            ) : (
              <span className="ppt-creation-pill">{c.auto}</span>
            )}
            <span className="ppt-creation-pill">
              {pages.length} {c.pages}
            </span>
          </div>
        </div>
        {draft.replacesExisting && (
          <p className="ppt-outline-warning ppt-creation-warning">
            {draft.retainedPages
              ? lang.startsWith('zh')
                ? `已生成 ${draft.retainedPages} 页。只修改待生成页会保留已完成页。修改已完成页或调整总页数将重新生成整份文稿。`
                : `${draft.retainedPages} pages already generated. Edit only unfinished pages to keep them. Changing a completed page or the page count rebuilds the deck.`
              : c.replaceNotice}
          </p>
        )}
        <div className="ppt-outline-workbench-body">
          <aside className="ppt-outline-nav">
            <div className="ppt-outline-nav-heading">
              <strong>{editor.navigator}</strong>
              <button
                disabled={pages.length >= OUTLINE_PAGE_LIMIT}
                onClick={() => add()}
                title={editor.addAfter}
                aria-label={c.addPage}
              >
                ＋
              </button>
            </div>
            <div className="ppt-outline-nav-list" role="listbox" aria-label={editor.navigator}>
              {pages.map((p, i) => (
                <button
                  key={p.key}
                  role="option"
                  aria-selected={p.key === chosen?.key}
                  className={`ppt-outline-nav-row${p.key === chosen?.key ? ' active' : ''}${dragTarget === p.key ? ' drag-target' : ''}${!isValid(p) ? ' invalid' : ''}`}
                  tabIndex={p.key === chosen?.key ? 0 : -1}
                  data-outline-key={p.key}
                  onClick={() => setSelectedKey(p.key)}
                  draggable
                  onDragStart={(event) => {
                    draggedKey.current = p.key
                    event.dataTransfer.effectAllowed = 'move'
                    event.dataTransfer.setData('text/plain', String(p.key))
                  }}
                  onDragOver={(event) => {
                    if (draggedKey.current !== null) {
                      event.preventDefault()
                      event.dataTransfer.dropEffect = 'move'
                      setDragTarget(p.key)
                    }
                  }}
                  onDragLeave={() => setDragTarget((cur) => (cur === p.key ? null : cur))}
                  onDragEnd={() => {
                    draggedKey.current = null
                    setDragTarget(null)
                  }}
                  onDrop={(event) => {
                    event.preventDefault()
                    if (draggedKey.current !== null) reorder(draggedKey.current, p.key)
                    draggedKey.current = null
                    setDragTarget(null)
                  }}
                  onKeyDown={(event) => {
                    const target =
                      event.key === 'ArrowUp'
                        ? i - 1
                        : event.key === 'ArrowDown'
                          ? i + 1
                          : event.key === 'Home'
                            ? 0
                            : event.key === 'End'
                              ? pages.length - 1
                              : -1
                    if (target < 0 || target >= pages.length) return
                    event.preventDefault()
                    if (event.altKey) {
                      move(p.key, target - i)
                      return
                    }
                    const key = pages[target]!.key
                    setSelectedKey(key)
                    event.currentTarget.parentElement
                      ?.querySelector<HTMLElement>(`[data-outline-key="${key}"]`)
                      ?.focus()
                  }}
                >
                  <span className="ppt-outline-drag" title={editor.drag} aria-hidden>
                    ⋮⋮
                  </span>
                  <span className="ppt-outline-nav-number">{String(i + 1).padStart(2, '0')}</span>
                  <span className="ppt-outline-nav-text">
                    <strong>{p.title.trim() || editor.emptyTitle}</strong>
                    <small>{p.brief.trim().replace(/\s+/g, ' ') || editor.emptyContent}</small>
                  </span>
                </button>
              ))}
            </div>
            <button
              className="ppt-outline-add"
              disabled={pages.length >= OUTLINE_PAGE_LIMIT}
              onClick={() => add()}
            >
              ＋ {c.addPage}
            </button>
          </aside>
          {chosen && (
            <section className="ppt-outline-edit-pane">
              <div className="ppt-outline-edit-toolbar">
                <strong>{editor.editing.replace('{n}', String(index + 1))}</strong>
                <div className="ppt-outline-page-actions">
                  <button
                    title={c.moveUp}
                    aria-label={`${index + 1} ${c.moveUp}`}
                    disabled={index === 0}
                    onClick={() => move(chosen.key, -1)}
                  >
                    ↑
                  </button>
                  <button
                    title={c.moveDown}
                    aria-label={`${index + 1} ${c.moveDown}`}
                    disabled={index === pages.length - 1}
                    onClick={() => move(chosen.key, 1)}
                  >
                    ↓
                  </button>
                  <button
                    title={editor.duplicate}
                    aria-label={editor.duplicate}
                    disabled={pages.length >= OUTLINE_PAGE_LIMIT}
                    onClick={() => add(true)}
                  >
                    ⧉
                  </button>
                  <button
                    title={c.removePage}
                    aria-label={c.removePage}
                    disabled={pages.length <= 1}
                    onClick={remove}
                  >
                    ×
                  </button>
                </div>
              </div>
              <label className="ppt-outline-edit-title">
                <span>{c.pageTitle}</span>
                <input
                  ref={titleInput}
                  aria-label={`${index + 1} ${c.pageTitle}`}
                  value={chosen.title}
                  maxLength={OUTLINE_TITLE_LIMIT}
                  onChange={(e) => edit('title', e.target.value)}
                />
              </label>
              <label className="ppt-outline-edit-content">
                <span>{c.pageContent}</span>
                <textarea
                  aria-label={`${index + 1} ${c.pageContent}`}
                  value={chosen.brief}
                  maxLength={OUTLINE_BRIEF_LIMIT}
                  onChange={(e) => edit('brief', e.target.value)}
                />
              </label>
              <div className="ppt-outline-edit-hint">
                <span>{editor.contentHint}</span>
                <small>
                  {chosen.brief.length} / {OUTLINE_BRIEF_LIMIT}
                </small>
              </div>
            </section>
          )}
        </div>
        <footer className="ppt-creation-footer">
          <span>{valid ? `${pages.length} ${c.pages}` : c.outlineInvalid}</span>
          <div className="modal-actions">
            <button onClick={onCancel}>{c.cancel}</button>
            <button
              className="primary"
              disabled={!valid}
              onClick={() => {
                if (valid) onApprove(valid)
              }}
            >
              {c.generate} · {pages.length} {c.pages}
            </button>
          </div>
        </footer>
      </div>
    </div>
  )
}

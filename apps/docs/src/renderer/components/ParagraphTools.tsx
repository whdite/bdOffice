import type { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import {
  useCallback,
  useLayoutEffect,
  useRef,
  useState,
  type PointerEvent as ReactPointerEvent,
} from 'react'
import { createPortal } from 'react-dom'
import { setParaAttrs } from './ribbon-tabs'
import { paragraphIndents, cssLengthToTwips } from './Ruler'
import {
  bodyText,
  canReorder,
  paragraphDrag,
  reorderParagraph,
  type LayoutBase,
  type LayoutHandle,
  type SectionBoundary,
} from './paragraph-direct'
import './paragraph-tools.css'

interface Props {
  editor: Editor
  zoom: number
  zh: boolean
  layout: boolean
  grip: boolean
  trackChanges: boolean
  sections: readonly SectionBoundary[]
  settings: () => void
}

function activeParagraph(editor: Editor, zoom: number) {
  if (editor.isDestroyed || !editor.isEditable || editor.view.composing) return
  const { doc, selection } = editor.state
  const { $from, $to } = selection
  if (!$from.depth || !$from.sameParent($to) || !bodyText($from.parent)) return
  const el = editor.view.nodeDOM($from.before())
  if (!(el instanceof HTMLElement) || el.closest('[contenteditable="false"]')) return
  const page = editor.view.dom
  const scroll = page.closest('.editor-scroll')
  if (!scroll) return
  const rect = el.getBoundingClientRect(),
    viewport = scroll.getBoundingClientRect()
  const paper = page.getBoundingClientRect()
  if (
    !rect.height ||
    rect.width < 84 ||
    rect.bottom < viewport.top + 2 ||
    rect.top > viewport.bottom - 6 ||
    rect.right < viewport.left ||
    rect.left > viewport.right
  )
    return
  const cs = getComputedStyle(el)
  if (cs.direction === 'rtl' || cs.writingMode !== 'horizontal-tb') return
  const scale = page.offsetWidth ? paper.width / page.offsetWidth : zoom
  if (scale <= 0) return
  const perPx = 15 / scale
  const indents = paragraphIndents(editor)
  if ($from.parent.attrs.indentFirstLineChars != null)
    indents.firstLine = cssLengthToTwips(cs.textIndent) ?? indents.firstLine
  const x = Math.round((rect.left - paper.left) * perPx)
  const base: LayoutBase = {
    indents,
    body: {
      left: x - indents.left,
      right: x + Math.round(rect.width * perPx) + indents.right,
      inCell: $from.depth > 1,
    },
    width: Math.round(paper.width * perPx),
    before: $from.parent.attrs.spaceBefore ?? cssLengthToTwips(cs.marginBlockStart) ?? 0,
    after: $from.parent.attrs.spaceAfter ?? cssLengthToTwips(cs.marginBlockEnd) ?? 0,
  }
  const table = el.closest('table')
  const textStart = Math.min(rect.left, rect.left + indents.firstLine / perPx)
  const left = Math.max(
    viewport.left + 2,
    Math.min(textStart, table?.getBoundingClientRect().left ?? textStart) - 66,
  )
  if (left + 51 > textStart) return
  const top = Math.min(
    viewport.bottom - 29,
    Math.max(viewport.top + 2, rect.top + (Math.min(34, rect.height) - 26) / 2),
  )
  return {
    doc,
    el,
    rect,
    viewport,
    perPx,
    base,
    top,
    left,
    from: $from.start(),
    to: $from.end(),
    index: $from.index(0),
    nested: $from.depth !== 1,
  }
}
type Target = NonNullable<ReturnType<typeof activeParagraph>>
interface Guide {
  horizontal: boolean
  x: number
  y: number
  label: string
  width: number
  height: number
}

function dropTarget(editor: Editor, t: Target, x: number, y: number) {
  const { rect, viewport, doc, index } = t
  if (y < viewport.top || y > viewport.bottom || x < viewport.left || x > viewport.right) return
  const hit = editor.view.posAtCoords({
    left: Math.max(rect.left + 6, Math.min(x, rect.right - 6)),
    top: y,
  })
  if (!hit) return
  const pos = doc.resolve(hit.pos)
  const at = pos.index(0)
  const el = editor.view.nodeDOM(pos.posAtIndex(at, 0))
  if (!(el instanceof HTMLElement) || !bodyText(doc.maybeChild(at))) return
  const r = el.getBoundingClientRect()
  const below = y > r.top + r.height / 2
  const insert = at + (below ? 1 : 0)
  const dest = insert > index ? insert - 1 : insert
  return { dest, x: r.left, y: below ? r.bottom : r.top, width: r.width }
}

const handles: LayoutHandle[] = ['firstLine', 'hanging', 'left', 'right', 'before', 'after']

export function ParagraphTools({
  editor,
  zh,
  zoom,
  layout,
  grip,
  trackChanges,
  sections,
  settings,
}: Props) {
  const [target, setTarget] = useState<Target>()
  const [mode, setMode] = useState<'layout' | 'grip' | null>(null)
  const [guide, setGuide] = useState<Guide>()
  const root = useRef<HTMLDivElement>(null)
  const stop = useRef<(() => void) | null>(null)
  const suppressClick = useRef(false)
  const frame = useRef(0)
  const measure = useCallback(() => {
    if (frame.current) return
    frame.current = requestAnimationFrame(() => {
      frame.current = 0
      if (stop.current) return
      const next = activeParagraph(editor, zoom)
      setTarget(next)
      if (!next) setMode(null)
    })
  }, [editor, zoom])
  useLayoutEffect(() => {
    const content = editor.view.dom
    const observer = new ResizeObserver(measure)
    observer.observe(content)
    const onChange = () => {
      if (stop.current) stop.current()
      measure()
    }
    const onScroll = () => {
      stop.current?.()
      measure()
    }
    const outside = (e: PointerEvent) => {
      if (!root.current?.contains(e.target as Node)) setMode(null)
    }
    const escape = (e: KeyboardEvent) => {
      if (
        e.key === 'Escape' &&
        (stop.current ||
          root.current?.matches(':focus-within') ||
          root.current?.querySelector('.para-menu,.para-frame'))
      ) {
        e.preventDefault()
        e.stopPropagation()
        stop.current?.()
        setMode(null)
        editor.view.focus()
      }
    }
    const blur = () => {
      stop.current?.()
      setMode(null)
    }
    const hide = () => {
      setTarget(undefined)
      setMode(null)
      stop.current?.()
    }
    editor.on('selectionUpdate', onChange)
    editor.on('update', onChange)
    editor.on('focus', measure)
    content.addEventListener('compositionstart', hide)
    content.addEventListener('compositionend', measure)
    document.addEventListener('pointerdown', outside, true)
    window.addEventListener('scroll', onScroll, true)
    window.addEventListener('resize', onScroll)
    window.addEventListener('keydown', escape, true)
    window.addEventListener('blur', blur)
    measure()
    return () => {
      editor.off('selectionUpdate', onChange)
      editor.off('update', onChange)
      editor.off('focus', measure)
      observer.disconnect()
      content.removeEventListener('compositionstart', hide)
      content.removeEventListener('compositionend', measure)
      document.removeEventListener('pointerdown', outside, true)
      window.removeEventListener('scroll', onScroll, true)
      window.removeEventListener('resize', onScroll)
      window.removeEventListener('keydown', escape, true)
      window.removeEventListener('blur', blur)
      stop.current?.()
      cancelAnimationFrame(frame.current)
      frame.current = 0
    }
  }, [editor, measure])
  useLayoutEffect(() => {
    if ((mode === 'layout' && !layout) || (mode === 'grip' && !grip)) setMode(null)
  }, [layout, grip, mode])
  if (!target) return null
  const t = target
  const { rect, perPx, doc, index, viewport } = t
  const live = () =>
    !editor.isDestroyed &&
    editor.isEditable &&
    !editor.view.composing &&
    t.el.isConnected &&
    editor.state.doc === doc
  const movable = !trackChanges && !t.nested
  const allowed = (dest: number) => movable && canReorder(doc, index, dest, sections)
  const move = (dest: number) => {
    if (live() && allowed(dest)) reorderParagraph(editor, doc, index, dest, sections)
    setMode(null)
  }
  const apply = (attrs: Record<string, unknown>) => {
    if (!live()) return
    // A completed drag is one user decision, even when consecutive drags
    // target the same paragraph within ProseMirror's history grouping window.
    editor.view.dispatch(closeHistory(editor.state.tr))
    setParaAttrs(editor, attrs, { from: t.from, to: t.to })
    editor.view.dispatch(closeHistory(editor.state.tr))
    measure()
  }
  const names: Record<LayoutHandle, string> = zh
    ? {
        firstLine: '首行缩进',
        hanging: '悬挂缩进',
        left: '左缩进',
        right: '右缩进',
        before: '段前间距',
        after: '段后间距',
      }
    : {
        firstLine: 'First line',
        hanging: 'Hanging indent',
        left: 'Left indent',
        right: 'Right indent',
        before: 'Space before',
        after: 'Space after',
      }
  const start = (e: ReactPointerEvent<HTMLButtonElement>, key: LayoutHandle | 'move') => {
    if (e.button !== 0 || !live()) return
    e.preventDefault()
    suppressClick.current = false
    if (key === 'move' && !movable) return
    const { pointerId, clientX: x0, clientY: y0 } = e
    const source = e.currentTarget
    const box = source.getBoundingClientRect()
    const x = box.left + box.width / 2,
      y = box.top + box.height / 2
    const vertical = key === 'before' || key === 'after'
    let dragged = false
    const finish = () => {
      stop.current = null
      window.removeEventListener('pointermove', drag, true)
      window.removeEventListener('pointerup', up, true)
      window.removeEventListener('pointercancel', finish, true)
      if (source.hasPointerCapture(pointerId)) source.releasePointerCapture(pointerId)
      setGuide(undefined)
    }
    const drag = (p: PointerEvent) => {
      if (p.pointerId !== pointerId) return
      if (!live()) {
        finish()
        return
      }
      if (!dragged && Math.hypot(p.clientX - x0, p.clientY - y0) < 4) return
      dragged = true
      if (key === 'move') {
        suppressClick.current = true
        const drop = dropTarget(editor, t, p.clientX, p.clientY)
        setGuide(
          drop && allowed(drop.dest)
            ? { ...drop, height: 2, horizontal: true, label: zh ? '移动段落' : 'Move paragraph' }
            : undefined,
        )
        return
      }
      const diff = (vertical ? p.clientY - y0 : p.clientX - x0) * perPx
      const result = paragraphDrag(t.base, key, diff, p.altKey)
      setGuide({
        x: vertical ? rect.left : x + result.delta / perPx,
        y: vertical ? y + result.delta / perPx : rect.top,
        width: vertical ? rect.width : 1,
        height: vertical ? 1 : rect.height,
        horizontal: vertical,
        label: names[key] + ' ' + Number((result.value / 20).toFixed(1)) + (zh ? ' 磅' : ' pt'),
      })
    }
    const up = (p: PointerEvent) => {
      if (p.pointerId !== pointerId) return
      finish()
      if (!dragged || !live()) return
      if (key === 'move') {
        const drop = dropTarget(editor, t, p.clientX, p.clientY)
        if (drop) move(drop.dest)
      } else {
        const result = paragraphDrag(
          t.base,
          key,
          (vertical ? p.clientY - y0 : p.clientX - x0) * perPx,
          p.altKey,
        )
        if (result.delta) apply(result.attrs)
      }
    }
    source.setPointerCapture(pointerId)
    stop.current = finish
    window.addEventListener('pointermove', drag, true)
    window.addEventListener('pointerup', up, true)
    window.addEventListener('pointercancel', finish, true)
  }
  const gripName = zh ? '段落柄' : 'Paragraph handle'
  const layoutName = zh ? '段落布局' : 'Paragraph layout'
  const openSettings = () => {
    setMode(null)
    if (live()) settings()
  }
  const first = t.base.indents.firstLine / perPx
  const showLayout = layout && mode === 'layout'
  const showMenu = grip && mode === 'grip'
  const menuTop = t.top + 210 > viewport.bottom ? Math.max(viewport.top, t.top - 179) : t.top + 30
  return createPortal(
    <div
      ref={root}
      className="doc-para-tools"
      style={{
        clipPath: `inset(${Math.max(0, viewport.top)}px ${Math.max(0, window.innerWidth - viewport.right)}px ${Math.max(0, window.innerHeight - viewport.bottom)}px ${Math.max(0, viewport.left)}px)`,
      }}
      onMouseDown={(e) => e.preventDefault()}
    >
      <div
        className="para-switches"
        style={{ top: t.top, left: t.left + (grip && layout ? 0 : 25) }}
      >
        {grip && (
          <button
            type="button"
            className="para-grip"
            aria-expanded={showMenu}
            aria-label={gripName}
            title={
              movable
                ? zh
                  ? '段落柄 · 点击操作，拖动排序'
                  : 'Click for actions or drag to reorder'
                : gripName
            }
            onPointerDown={(e) => start(e, 'move')}
            onClick={(e) => {
              if (e.detail && suppressClick.current) {
                suppressClick.current = false
                return
              }
              setMode(showMenu ? null : 'grip')
            }}
          >
            <svg viewBox="0 0 18 18" fill="currentColor" aria-hidden="true">
              {[4, 9, 14].flatMap((y) =>
                [6, 12].map((x) => <circle key={x + '-' + y} cx={x} cy={y} r="1.5" />),
              )}
            </svg>
          </button>
        )}
        {layout && (
          <button
            type="button"
            className="para-layout"
            aria-pressed={showLayout}
            aria-label={layoutName}
            title={layoutName}
            onClick={() => setMode(showLayout ? null : 'layout')}
          >
            <svg
              viewBox="0 0 18 18"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.45"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <path d="M3 3h12M8 7h7M8 11h7M3 15h12M3 7l2 2-2 2" />
            </svg>
          </button>
        )}
      </div>
      {showMenu && (
        <div
          className="para-menu"
          role="group"
          aria-label={gripName}
          style={{ top: menuTop, left: Math.min(t.left, viewport.right - 181) }}
        >
          <button
            type="button"
            onClick={() => {
              if (live()) editor.chain().focus().setTextSelection({ from: t.from, to: t.to }).run()
              setMode(null)
            }}
          >
            {zh ? '选中本段' : 'Select paragraph'}
          </button>
          {layout && (
            <button type="button" onClick={() => setMode('layout')}>
              {layoutName}
            </button>
          )}
          <button type="button" disabled={!allowed(index - 1)} onClick={() => move(index - 1)}>
            {zh ? '上移一段' : 'Move up'}
          </button>
          <button type="button" disabled={!allowed(index + 1)} onClick={() => move(index + 1)}>
            {zh ? '下移一段' : 'Move down'}
          </button>
          <button type="button" onClick={openSettings}>
            {zh ? '段落设置…' : 'Paragraph settings…'}
          </button>
        </div>
      )}
      {showLayout && (
        <div
          className="para-frame"
          style={{ left: rect.left, top: rect.top, width: rect.width, height: rect.height }}
        >
          {handles.map((key) => {
            const vertical = key === 'before' || key === 'after'
            const label = names[key]
            return (
              <button
                key={key}
                type="button"
                className={'para-knob ' + key}
                aria-label={label}
                title={label + (zh ? ' · 拖动或使用方向键调整' : ' · Drag or use arrow keys')}
                style={key === 'firstLine' ? { left: first } : undefined}
                onPointerDown={(e) => start(e, key)}
                onDoubleClick={openSettings}
                onKeyDown={(e) => {
                  const direction =
                    e.key === (vertical ? 'ArrowUp' : 'ArrowLeft')
                      ? -1
                      : e.key === (vertical ? 'ArrowDown' : 'ArrowRight')
                        ? 1
                        : 0
                  if (!direction) return
                  e.preventDefault()
                  e.stopPropagation()
                  const result = paragraphDrag(t.base, key, direction * (vertical ? 20 : 90), true)
                  if (result.delta) apply(result.attrs)
                }}
              />
            )
          })}
        </div>
      )}
      {guide && (
        <div
          className="para-guide"
          style={{ left: guide.x, top: guide.y, width: guide.width, height: guide.height }}
        >
          <span
            style={{
              left: guide.horizontal
                ? Math.max(0, guide.width / 2 - 70)
                : Math.min(6, viewport.right - guide.x - 156),
              top: guide.y < viewport.top + 35 ? 9 : -31,
            }}
          >
            {guide.label}
          </span>
        </div>
      )}
    </div>,
    document.body,
  )
}

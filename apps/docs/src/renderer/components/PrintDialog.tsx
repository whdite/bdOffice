/**
 * Print dialog modeled on Word's print sheet (same pattern as the slides app):
 * live page preview on the left (a scaled clone of the pagination-preview page
 * that will actually print), printer/copies/duplex and range options on the
 * right (a chosen printer prints silently; "System print dialog" defers to the OS). "Print" hides the
 * unselected .pv-page sheets via pv-print-skip and hands the preview pages to
 * the system print dialog.
 *
 * The pagination preview must be mounted (the App opens it, visually hidden,
 * when the dialog opens): its .pv-page boxes are both the print source and the
 * preview source, so what the dialog shows is exactly what prints.
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { copyPrintSheet, watchPrintPages } from '../print-preview-sync'
import type { Editor } from '@tiptap/core'
import type { PrintDuplex, PrintPaper, PrinterInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { blockIdAtSelection, initialPrintPageIndex, pageBlockIds } from '../print-page-of-selection'
import { parsePrintRange } from '../print-range'
import { planPrintTurns, type SheetPx } from '../print-turn'
import { clearPrintZoom, setPrintZoom } from '../print-zoom'

type RangeMode = 'all' | 'current' | 'custom'

/// Printer option values that are not device names (Electron: '' = OS default).
const DEFAULT_PRINTER = ''
const SYSTEM_DIALOG = '\u0000system-dialog'
// macOS's print sheet already carries copies/duplex/paper, so it stays the
// default there; Windows 11's dialog buries them under "More settings".
const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

const pvPages = (): HTMLElement[] => [
  ...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'),
]

/** The job's paper in twips, from the preview sheets' layout boxes: the
 * pagination slices pages at the section geometry (96 px per inch), so a
 * sheet's box maps back 1:1. Undefined when no sheet exists yet — the CUPS
 * route then keeps Chromium's default paper rather than printing a wrong size. */
function paperTwips(paper: SheetPx | undefined): PrintPaper | undefined {
  if (!paper || !(paper.w > 0) || !(paper.h > 0)) return undefined
  return { widthTwips: Math.round(paper.w * 15), heightTwips: Math.round(paper.h * 15) }
}

export function PrintDialog({
  onClose,
  setStatus,
  editor,
  physicalPage,
}: {
  physicalPage?: number
  onClose: () => void
  setStatus: (s: string) => void
  editor: Editor | null
}) {
  const { t } = useI18n()
  const [pageCount, setPageCount] = useState(0)
  const [page, setPage] = useState(0)
  /** The initial preview page is resolved once the sheets exist; later navigation wins. */
  const initialPageRef = useRef(0)
  const browsed = useRef(false)
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [customRange, setCustomRange] = useState('')
  const [printing, setPrinting] = useState(false)
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [deviceName, setDeviceName] = useState(IS_MAC ? SYSTEM_DIALOG : DEFAULT_PRINTER)
  const [copies, setCopies] = useState(1)
  const [collate, setCollate] = useState(true)
  const [duplex, setDuplex] = useState<PrintDuplex>('simplex')
  const systemDialog = deviceName === SYSTEM_DIALOG
  const paneRef = useRef<HTMLDivElement | null>(null)
  const hostRef = useRef<HTMLDivElement | null>(null)

  const dialogRef = useRef<HTMLDivElement>(null)
  const [sheetRevision, setSheetRevision] = useState(0)
  useEffect(
    () =>
      watchPrintPages(document.body, (sheets) => {
        const n = sheets.length
        setPageCount(n)
        if (!n) return
        if (!browsed.current && initialPageRef.current !== n) {
          initialPageRef.current = n
          // New paragraphs have no docxIndex. A long paragraph may span several
          // sheets and displayed numbering can restart, so prefer the physical cut.
          const caret = physicalPage
          setPage(
            caret != null && caret >= 0 && caret < n
              ? caret
              : initialPrintPageIndex(pageBlockIds(sheets), blockIdAtSelection(editor)),
          )
        } else setPage((old) => Math.min(old, n - 1))
        setSheetRevision((rev) => rev + 1)
      }),
    [editor, physicalPage],
  )

  useEffect(() => {
    let alive = true
    window.desktop
      .listPrinters()
      .then((list) => {
        if (alive) setPrinters(list)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  useEffect(() => {
    const previous = document.activeElement
    const dialog = dialogRef.current
    dialog?.focus({ preventScroll: true })
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        // Native selects still get Escape. Closing this sheet requires Cancel.
        e.stopPropagation()
        return
      }
      if (e.key !== 'Tab' || !dialog) return
      const items = Array.from(
        dialog.querySelectorAll<HTMLElement>('button:enabled,input:enabled,select:enabled'),
      ).filter((el) => !el.closest('[inert]') && el.getClientRects().length)
      const first = items[0],
        last = items.at(-1)
      if (
        !first ||
        !last ||
        !dialog.contains(document.activeElement) ||
        document.activeElement === dialog ||
        document.activeElement === (e.shiftKey ? first : last)
      ) {
        e.preventDefault()
        ;(e.shiftKey ? last : first)?.focus()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => {
      window.removeEventListener('keydown', onKey, true)
      if (previous instanceof HTMLElement && previous.isConnected)
        previous.focus({ preventScroll: true })
    }
  }, [])

  const current = Math.min(page, Math.max(0, pageCount - 1))
  const ready = pageCount > 0

  /** 0-based page indices selected by the range options (null = invalid custom range) */
  const selected: number[] | null =
    rangeMode === 'all'
      ? Array.from({ length: pageCount }, (_x, i) => i)
      : rangeMode === 'current'
        ? [current]
        : parsePrintRange(customRange, pageCount)
  const rangeInvalid = rangeMode === 'custom' && selected === null

  /** Scale the cloned page so the whole sheet fits the preview pane (Word-style single-page fit) */
  const applyZoom = useCallback(() => {
    const pane = paneRef.current
    const host = hostRef.current
    const pageEl = host?.firstElementChild as HTMLElement | null
    if (!pane || !host || !pageEl) return
    host.style.zoom = '1'
    const w = pageEl.offsetWidth
    const h = pageEl.offsetHeight
    if (w > 0 && h > 0) {
      host.style.zoom = String(Math.min((pane.clientWidth - 36) / w, (pane.clientHeight - 36) / h))
    }
  }, [])

  useLayoutEffect(() => {
    const host = hostRef.current
    if (!host || printing) return
    const source = pvPages()[current]
    if (!source) {
      host.replaceChildren()
      return
    }
    host.replaceChildren(copyPrintSheet(source))
    applyZoom()
  }, [sheetRevision, current, applyZoom, printing])

  // `ready` in the deps: the pane only mounts once pages exist, so the observer
  // must (re)attach after the first pageCount update, not just on dialog mount
  useEffect(() => {
    const pane = paneRef.current
    if (!pane) return
    const ro = new ResizeObserver(applyZoom)
    ro.observe(pane)
    return () => ro.disconnect()
  }, [applyZoom, ready])

  const doPrint = async () => {
    const els = pvPages()
    if (!selected || selected.length === 0 || printing || els.length !== pageCount) return
    const sel = new Set(selected)
    setPrinting(true)
    // pv-print-skip only takes effect in the print stylesheet: the on-screen
    // (hidden) preview keeps its layout while unselected sheets don't print.
    els.forEach((el, i) => el.classList.toggle('pv-print-skip', !sel.has(i)))
    // `offsetWidth`/`offsetHeight` ignore the preview's visual zoom
    const plan = planPrintTurns(els.map((el) => ({ w: el.offsetWidth, h: el.offsetHeight })))
    els.forEach((el, i) => {
      const turn = plan?.turns[i] ?? null
      el.classList.toggle('pv-print-turn', turn !== null)
      if (turn !== null && turn < 1) el.style.setProperty('--pv-turn-scale', String(turn))
    })
    const scale = setPrintZoom('printer')
    try {
      const r = await window.desktop.print(
        scale,
        systemDialog ? { deviceName: null } : { deviceName, copies, collate, duplex },
        paperTwips(plan?.paper),
      )
      if (r.ok) {
        onClose()
        return
      }
      if (r.error) setStatus(t('appPrintFailed', { error: r.error }))
      // not ok without an error = canceled in the system dialog: keep the dialog open
    } finally {
      clearPrintZoom()
      els.forEach((el) => {
        el.classList.remove('pv-print-skip', 'pv-print-turn')
        el.style.removeProperty('--pv-turn-scale')
      })
      setPrinting(false)
    }
  }

  return (
    <div
      className="modal-backdrop"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) e.preventDefault()
      }}
    >
      <div
        className="modal print-dialog"
        ref={dialogRef}
        role="dialog"
        aria-modal="true"
        aria-labelledby="print-dialog-title"
        tabIndex={-1}
      >
        <h2 id="print-dialog-title">{t('appPrintTitle')}</h2>
        <div className="print-dialog-body">
          <div className="print-preview-pane">
            {ready ? (
              <>
                <div className="print-preview-page" ref={paneRef}>
                  <div className="print-preview-zoom" ref={hostRef} />
                </div>
                <div className="print-preview-nav">
                  <button
                    aria-label={t('appPrintPrevPage')}
                    title={t('appPrintPrevPage')}
                    disabled={current <= 0}
                    onClick={() => {
                      browsed.current = true
                      setPage(current - 1)
                    }}
                  >
                    ‹
                  </button>
                  <span>
                    {current + 1} / {pageCount}
                  </span>
                  <button
                    aria-label={t('appPrintNextPage')}
                    title={t('appPrintNextPage')}
                    disabled={current >= pageCount - 1}
                    onClick={() => {
                      browsed.current = true
                      setPage(current + 1)
                    }}
                  >
                    ›
                  </button>
                </div>
              </>
            ) : (
              <div className="print-preview-empty">{t('appPrintRendering')}</div>
            )}
          </div>
          <div className="print-options">
            <fieldset disabled={printing}>
              <legend>{t('appPrintPrinter')}</legend>
              <select
                className="print-select"
                value={deviceName}
                onChange={(e) => setDeviceName(e.target.value)}
              >
                <option value={DEFAULT_PRINTER}>{t('appPrintDefaultPrinter')}</option>
                {printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
                <option value={SYSTEM_DIALOG}>{t('appPrintSystemDialog')}</option>
              </select>
              <label className="print-field">
                <span>{t('appPrintCopies')}</span>
                <input
                  type="number"
                  className="print-copies"
                  min={1}
                  max={999}
                  value={copies}
                  disabled={systemDialog}
                  onChange={(e) =>
                    setCopies(Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)))
                  }
                />
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  checked={collate}
                  disabled={systemDialog || copies < 2}
                  onChange={(e) => setCollate(e.target.checked)}
                />
                {t('appPrintCollate')}
              </label>
              <label className="print-field">
                <span>{t('appPrintDuplex')}</span>
                <select
                  className="print-select"
                  value={duplex}
                  disabled={systemDialog}
                  onChange={(e) => setDuplex(e.target.value as PrintDuplex)}
                >
                  {DUPLEX_MODES.map((m) => (
                    <option key={m} value={m}>
                      {t(
                        m === 'simplex'
                          ? 'appPrintDuplexOff'
                          : m === 'longEdge'
                            ? 'appPrintDuplexLong'
                            : 'appPrintDuplexShort',
                      )}
                    </option>
                  ))}
                </select>
              </label>
            </fieldset>
            <fieldset disabled={printing}>
              <legend>{t('appPrintRange')}</legend>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'current'}
                  onChange={() => setRangeMode('current')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'custom'}
                  onChange={() => setRangeMode('custom')}
                />
                {t('appPrintRangeCustom')}
              </label>
              <input
                type="text"
                className={`print-range-input ${rangeInvalid ? 'invalid' : ''}`}
                placeholder={t('appPrintRangeHint')}
                value={customRange}
                disabled={rangeMode !== 'custom'}
                onFocus={() => setRangeMode('custom')}
                onChange={(e) => setCustomRange(e.target.value)}
              />
            </fieldset>
            <div className="print-page-count">
              {ready && selected && selected.length > 0
                ? t('appPrintPageCount', { n: selected.length })
                : ''}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button disabled={printing} onClick={onClose}>
            {t('appCancel')}
          </button>
          <button
            className="primary"
            disabled={!ready || !selected || selected.length === 0 || printing}
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}

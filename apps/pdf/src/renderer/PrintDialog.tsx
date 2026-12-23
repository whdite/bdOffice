import { useEffect, useRef, useState } from 'react'
/** The PDF print dialog; every field comes off usePrintJob's return value, it owns no state. */
import { useI18n } from './i18n/locale'
import { IS_MAC, PRINT_DUPLEX_MODES, PRINT_SYSTEM_DIALOG, type PrintJobApi } from './usePrintJob'
import type { PageParity } from './print'
import type { PrintDuplex } from '../shared/ipc'

interface DragState {
  pointerId: number
  startX: number
  startY: number
  baseLeft: number
  baseTop: number
  width: number
  height: number
  moved: boolean
}

export function PrintDialog({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  const maskRef = useRef<HTMLDivElement>(null)
  const dialogRef = useRef<HTMLDivElement>(null)
  const dragRef = useRef<DragState | null>(null)
  const offsetRef = useRef({ x: 0, y: 0 })
  const [offset, setOffset] = useState({ x: 0, y: 0 })
  const suppressMaskClickRef = useRef(false)
  // every reopen starts where the dialog opens, not where it was dragged to
  useEffect(() => {
    if (!print.printDlg) {
      dragRef.current = null
      suppressMaskClickRef.current = false
      offsetRef.current = { x: 0, y: 0 }
      setOffset({ x: 0, y: 0 })
    }
  }, [print.printDlg])
  useEffect(() => {
    if (!print.printDlg) return
    const recenter = () => {
      dragRef.current = null
      offsetRef.current = { x: 0, y: 0 }
      setOffset(offsetRef.current)
    }
    window.addEventListener('resize', recenter)
    return () => window.removeEventListener('resize', recenter)
  }, [print.printDlg])
  // the mask covers the whole app, so mount only when open
  if (!print.printDlg) return null
  const onDragStart = (e: React.PointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    const dialog = dialogRef.current
    if (!dialog) return
    const rect = dialog.getBoundingClientRect()
    const current = offsetRef.current
    dragRef.current = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      baseLeft: rect.left - current.x,
      baseTop: rect.top - current.y,
      width: rect.width,
      height: rect.height,
      moved: false,
    }
    suppressMaskClickRef.current = false
    e.currentTarget.setPointerCapture(e.pointerId)
    e.preventDefault()
  }

  const onDragMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || drag.pointerId !== e.pointerId) return
    const dx = e.clientX - drag.startX
    const dy = e.clientY - drag.startY
    if (Math.abs(dx) > 2 || Math.abs(dy) > 2) drag.moved = true
    const maskRect = maskRef.current?.getBoundingClientRect()
    const bounds = maskRect ?? {
      left: 0,
      top: 0,
      right: window.innerWidth,
      bottom: window.innerHeight,
    }
    const minLeft = bounds.left
    const maxLeft = Math.max(minLeft, bounds.right - drag.width)
    const minTop = bounds.top
    const maxTop = Math.max(minTop, bounds.bottom - drag.height)
    const left = Math.min(maxLeft, Math.max(minLeft, drag.baseLeft + dx))
    const top = Math.min(maxTop, Math.max(minTop, drag.baseTop + dy))
    const next = { x: left - drag.baseLeft, y: top - drag.baseTop }
    offsetRef.current = next
    setOffset(next)
  }

  const onDragEnd = (e: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || drag.pointerId !== e.pointerId) return
    dragRef.current = null
    if (e.currentTarget.hasPointerCapture(e.pointerId)) {
      e.currentTarget.releasePointerCapture(e.pointerId)
    }
    if (drag.moved) {
      // the pointerup after a drag must not also count as a click on the mask
      suppressMaskClickRef.current = true
      window.setTimeout(() => {
        suppressMaskClickRef.current = false
      }, 0)
    }
  }
  return (
    <div ref={maskRef} className="pdf-modal-mask pdf-print-mask" onClick={() => {
      if (!suppressMaskClickRef.current) print.setPrintDlg(false)
    }}>
      <div ref={dialogRef} className="pdf-modal pdf-print-dialog" role="dialog" aria-modal="true" aria-label={t('print')}
        style={{ transform: `translate(${offset.x}px, ${offset.y}px)` }} onClick={(e) => e.stopPropagation()}>
        <div className="pdf-modal-title" onPointerDown={onDragStart} onPointerMove={onDragMove}
          onPointerUp={onDragEnd} onPointerCancel={onDragEnd} onLostPointerCapture={onDragEnd}>{t('print')}</div>
        <label className="pdf-modal-row pdf-print-field">
          <span>{t('printPrinter')}</span>
          <select
            className="pdf-modal-input"
            value={print.printDevice}
            onChange={(e) => {
              const request = ++print.driverOptionsRequest.current
              print.setPrintDevice(e.target.value)
              print.setDriverChoices({})
              print.setDriverOptions([])
              if (e.target.value && IS_MAC)
                void window.pdfApi
                  .printerOptions(e.target.value)
                  .then((options) => {
                    if (request === print.driverOptionsRequest.current)
                      print.setDriverOptions(options)
                  })
                  .catch(() => {
                    if (request === print.driverOptionsRequest.current) print.setDriverOptions([])
                  })
            }}
          >
            <option value="">{t('printDefaultPrinter')}</option>
            {print.printers.map((p) => (
              <option key={p.name} value={p.name}>
                {p.displayName}
              </option>
            ))}
            <option value={PRINT_SYSTEM_DIALOG}>{t('printSystemDialog')}</option>
          </select>
        </label>
        <div className="pdf-modal-row pdf-print-field">
          <label className="pdf-print-copies">
            <span>{t('printCopies')}</span>
            <input
              className="pdf-modal-input"
              type="number"
              min={1}
              max={999}
              value={print.printCopies}
              disabled={print.printDevice === PRINT_SYSTEM_DIALOG}
              onChange={(e) =>
                print.setPrintCopies(
                  Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)),
                )
              }
            />
          </label>
          <label className="pdf-modal-check">
            <input
              type="checkbox"
              checked={print.printCollate}
              disabled={print.printDevice === PRINT_SYSTEM_DIALOG || print.printCopies < 2}
              onChange={(e) => print.setPrintCollate(e.target.checked)}
            />
            {t('printCollate')}
          </label>
        </div>
        <label className="pdf-modal-row pdf-print-field">
          <span>{t('printDuplex')}</span>
          <select
            className="pdf-modal-input"
            value={print.printDuplex}
            disabled={print.printDevice === PRINT_SYSTEM_DIALOG}
            onChange={(e) => print.setPrintDuplex(e.target.value as PrintDuplex)}
          >
            {PRINT_DUPLEX_MODES.map((m) => (
              <option key={m} value={m}>
                {t(
                  m === 'simplex'
                    ? 'printDuplexOff'
                    : m === 'longEdge'
                      ? 'printDuplexLong'
                      : 'printDuplexShort',
                )}
              </option>
            ))}
          </select>
        </label>
        {print.driverOptions.map((group) => (
          <label key={group.name} className="pdf-modal-row pdf-print-field">
            <span>{group.translation}</span>
            <select
              className="pdf-modal-input"
              value={print.driverChoices[group.name] ?? group.defaultValue ?? group.values[0]}
              onChange={(e) =>
                print.setDriverChoices((c) => ({ ...c, [group.name]: e.target.value }))
              }
            >
              {group.values.map((v) => (
                <option key={v} value={v}>
                  {v}
                </option>
              ))}
            </select>
          </label>
        ))}
        <div className="pdf-print-divider" />
        <label className="pdf-modal-row">
          <input
            type="radio"
            name="print-range"
            checked={print.printMode === 'all'}
            onChange={() => {
              print.setPrintMode('all')
              print.setPrintInvalid(false)
            }}
          />
          <span>{t('printRangeAll')}</span>
        </label>
        <label className="pdf-modal-row">
          <input
            type="radio"
            name="print-range"
            checked={print.printMode === 'current'}
            onChange={() => {
              print.setPrintMode('current')
              print.setPrintInvalid(false)
            }}
          />
          <span>
            {t('printRangeCurrent')} ({print.printCurrentPage})
          </span>
        </label>
        <label className="pdf-modal-row">
          <input
            type="radio"
            name="print-range"
            checked={print.printMode === 'custom'}
            onChange={() => print.setPrintMode('custom')}
          />
          <span>{t('printRangeCustom')}</span>
        </label>
        {print.printMode === 'custom' && (
          <input
            className={`pdf-modal-input${print.printInvalid ? ' invalid' : ''}`}
            value={print.printInput}
            placeholder={t('printRangeHint')}
            autoFocus
            onChange={(e) => {
              print.setPrintInput(e.target.value)
              print.setPrintInvalid(false)
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') print.confirmPrint()
              else if (e.key === 'Escape') print.setPrintDlg(false)
            }}
          />
        )}
        <label className="pdf-modal-row pdf-print-field">
          <span>{t('printSubset')}</span>
          <select
            className="pdf-modal-input"
            value={print.printParity}
            onChange={(e) => {
              print.setPrintParity(e.target.value as PageParity)
              print.setPrintInvalid(false)
            }}
          >
            <option value="all">{t('printSubsetAll')}</option>
            <option value="odd">{t('printSubsetOdd')}</option>
            <option value="even">{t('printSubsetEven')}</option>
          </select>
        </label>
        {print.printInvalid && print.printMode !== 'custom' && (
          <div className="pdf-modal-hint pdf-print-empty">{t('printSubsetEmpty')}</div>
        )}
        <div className="pdf-modal-actions">
          <button className="pdf-modal-btn" onClick={() => print.setPrintDlg(false)}>
            {t('cancel')}
          </button>
          <button className="pdf-modal-btn primary" onClick={print.confirmPrint}>
            {t('print')}
          </button>
        </div>
      </div>
    </div>
  )
}

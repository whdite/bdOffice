import { useEffect, useRef } from 'react'
import { createWheelPager } from '@genoffice/ui'

export type ShowDirection = 'next' | 'prev'

/** Notch deltas in line/page mode are discrete. Pixel deltas go through
 * the editor's existing trackpad momentum filter. */
export function showWheelDelta(e: WheelEvent): number {
  if (
    e.defaultPrevented ||
    e.ctrlKey ||
    e.metaKey ||
    e.altKey ||
    e.shiftKey ||
    e.buttons ||
    !Number.isFinite(e.deltaY) ||
    !e.deltaY ||
    Math.abs(e.deltaX) >= Math.abs(e.deltaY)
  )
    return 0
  return e.deltaMode === 0 ? e.deltaY : Math.sign(e.deltaY) * 120
}

/** Only the show surface captures the wheel. Retain the gesture state
 * between React commits so a momentum tail cannot advance another build. */
export function useShowWheel(step: ((direction: ShowDirection) => void) | null) {
  const surface = useRef<HTMLDivElement>(null)
  const action = useRef(step)
  action.current = step
  useEffect(() => {
    const pager = createWheelPager()
    const onWheel = (event: WheelEvent) => {
      const target = event.target
      if (
        !action.current ||
        !(target instanceof Element) ||
        !surface.current?.contains(target) ||
        target.closest(
          '.ctx-menu,.ss-grid,button,input,textarea,select,[contenteditable="true"],[role="slider"],video[controls],audio[controls]',
        )
      )
        return
      const delta = showWheelDelta(event)
      if (!delta) return
      event.preventDefault()
      event.stopPropagation()
      const flip = pager.feed(delta, event.timeStamp)
      if (flip) action.current(flip > 0 ? 'next' : 'prev')
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [])
  return surface
}

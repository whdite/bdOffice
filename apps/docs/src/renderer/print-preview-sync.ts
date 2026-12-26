/** The print dialog and the driver consume the same pagination DOM. A layout
 * pass can replace a sheet without changing the number of sheets. */
export function watchPrintPages(
  parent: HTMLElement,
  update: (sheets: HTMLElement[]) => void,
): () => void {
  let frame = 0
  let root: HTMLElement | null = null
  let stopped = false
  const schedule = () => {
    if (stopped || frame) return
    frame = requestAnimationFrame(() => {
      frame = 0
      if (!root?.isConnected) bind()
      update(root ? Array.from(root.querySelectorAll<HTMLElement>('.pv-page')) : [])
    })
  }
  const content = new MutationObserver(schedule)
  const mount = new MutationObserver(() => {
    if (!root?.isConnected || !parent.contains(root)) schedule()
  })
  function bind() {
    content.disconnect()
    root?.removeEventListener('load', schedule, true)
    root = parent.querySelector<HTMLElement>('.pagination-preview')
    if (!root) return
    // Observe only the source tree. Cloning and fitting the thumbnail must not
    // schedule another pass or trigger a loop when a large document opens.
    content.observe(root, { subtree: true, childList: true, characterData: true, attributes: true })
    root.addEventListener('load', schedule, true)
  }
  mount.observe(parent, { childList: true, subtree: true })
  bind()
  schedule()
  document.fonts?.addEventListener?.('loadingdone', schedule)
  return () => {
    stopped = true
    if (frame) cancelAnimationFrame(frame)
    mount.disconnect()
    content.disconnect()
    root?.removeEventListener('load', schedule, true)
    document.fonts?.removeEventListener?.('loadingdone', schedule)
  }
}

export function copyPrintSheet(sheet: HTMLElement): HTMLElement {
  const copy = sheet.cloneNode(true) as HTMLElement
  copy.classList.remove('pv-print-skip', 'pv-print-turn')
  copy.style.removeProperty('--pv-turn-scale')
  copy.querySelector('.pv-pageno')?.remove()
  // cloneNode omits the pixel buffer, which would blank canvas-based objects.
  const originals = sheet.querySelectorAll('canvas')
  copy.querySelectorAll('canvas').forEach((canvas, i) => {
    const src = originals[i]
    if (src?.width && src?.height) canvas.getContext('2d')?.drawImage(src, 0, 0)
  })
  copy
    .querySelectorAll('img[loading="lazy"]')
    .forEach((img) => img.setAttribute('loading', 'eager'))
  copy.setAttribute('aria-hidden', 'true')
  copy.inert = true
  return copy
}

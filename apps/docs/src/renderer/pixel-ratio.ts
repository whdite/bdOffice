/** A window moved between two monitors can keep its CSS width. Re-arm the
 * resolution query each time, including after a browser zoom change. */
export function watchPixelRatio(refresh: () => void): () => void {
  if (typeof window === 'undefined') return () => {}
  let last = window.devicePixelRatio || 1
  let query: MediaQueryList | undefined
  const arm = () => {
    query?.removeEventListener?.('change', check)
    query = window.matchMedia?.(`(resolution: ${last}dppx)`)
    query?.addEventListener?.('change', check)
  }
  const check = () => {
    const dpi = window.devicePixelRatio || 1
    if (last === dpi) return
    last = dpi
    arm()
    refresh()
  }
  arm()
  window.addEventListener('resize', check)
  return () => {
    window.removeEventListener('resize', check)
    query?.removeEventListener?.('change', check)
  }
}

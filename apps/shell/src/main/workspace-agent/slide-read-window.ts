/** A range probe may extend beyond the end of a deck. Never use this for writes. */
export function slideReadWindow(
  count: number,
  requested: readonly number[] | undefined,
  limit: number,
) {
  const total = requested?.length ? requested : undefined
  if (!total) {
    const length = Math.min(limit, count)
    return {
      indices: Array.from({ length }, (_, i) => i + 1),
      clipped: count > length,
      ...(count > length ? { coverage: { totalSlides: count, nextSlide: length + 1 } } : {}),
    }
  }
  if (total.some((n) => !Number.isInteger(n) || n < 1))
    throw Error('Every requested slide must exist (1-based).')
  const unique = [...new Set(total)]
  const indices = unique.filter((n) => n <= count)
  if (!indices.length)
    throw Error('Every requested slide must exist (1-based). Available slides: ' + count + '.')
  const unavailable = unique.filter((n) => n > count)
  return {
    indices,
    clipped: false,
    ...(unavailable.length
      ? {
          coverage: {
            totalSlides: count,
            missingSlides: unavailable.slice(0, 32),
            missingCount: unavailable.length,
          },
        }
      : {}),
  }
}

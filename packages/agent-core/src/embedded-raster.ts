/** Word and Markdown use PNG/JPEG/GIF in their existing insert writers. Decode a real
 * WebP locally first, including transparency; never reinterpret arbitrary markup as an image. */
export async function embeddingRaster(image: { base64: string; mime: string } | null) {
  if (!image) return null
  let prefix: string
  try {
    prefix = atob(image.base64.slice(0, 16))
  } catch {
    return image
  }
  if (!prefix.startsWith('RIFF') || prefix.slice(8, 12) !== 'WEBP') return image
  const bitmap = new Image()
  bitmap.src = 'data:image/webp;base64,' + image.base64
  try {
    await bitmap.decode()
  } catch {
    throw new Error('unsupported image format: the WebP image could not be decoded.')
  }
  if (
    !bitmap.naturalWidth ||
    !bitmap.naturalHeight ||
    bitmap.naturalWidth * bitmap.naturalHeight > 32_000_000
  )
    throw new Error('The WebP image is too large to embed as a PNG.')
  const canvas = document.createElement('canvas')
  canvas.width = bitmap.naturalWidth
  canvas.height = bitmap.naturalHeight
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('The WebP image could not be converted to PNG.')
  ctx.drawImage(bitmap, 0, 0)
  const result = canvas.toDataURL('image/png')
  if (!result.startsWith('data:image/png;base64,')) throw new Error('PNG conversion failed.')
  return { mime: 'image/png', base64: result.slice('data:image/png;base64,'.length) }
}

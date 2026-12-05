import { readFile, stat } from 'node:fs/promises'
import { inspectImageFile } from '@genoffice/file-parse/image-file'

export const MAX_LOCAL_PREVIEW_BYTES = 32 * 1024 * 1024
// Tool observations use agent-core's bounded, ephemeral image channel.
export const MAX_VISION_IMAGE_BYTES = 2 * 1024 * 1024 - 4
export interface LocalImagePayload {
  mime: string
  base64: string
  width?: number
  height?: number
  converted?: boolean
}
export type LocalImageDecoder = (input: {
  mime: string
  base64: string
  maxDimension: number
  maxBytes: number
}) => Promise<{ base64: string; width: number; height: number }>

/** The caller resolves an authorized path first. Reading never changes the
 * source file, executes its contents, or sends it to a service. */
export async function readLocalImage(
  path: string,
  options: { purpose: 'preview' | 'vision'; decode?: LocalImageDecoder },
): Promise<LocalImagePayload> {
  const info = await stat(path)
  if (!info.isFile() || info.size <= 0 || info.size > MAX_LOCAL_PREVIEW_BYTES)
    throw new Error('Image must be a regular file within the 32 MiB preview limit.')
  const bytes = await readFile(path)
  if (bytes.length > MAX_LOCAL_PREVIEW_BYTES) throw new Error('Image exceeds the preview limit.')
  const image = inspectImageFile(path, bytes)
  if (!image)
    throw new Error('Image format is invalid, unsafe, or inconsistent with its extension.')
  const raw = {
    mime: image.mime,
    base64: bytes.toString('base64'),
    ...(image.width ? { width: image.width } : {}),
    ...(image.height ? { height: image.height } : {}),
  }
  if (options.purpose === 'preview') return raw
  // Preserve common images as supplied when small. The sandbox decoder handles
  // extended formats and larger inputs locally, producing a bounded PNG.
  if (
    image.direct &&
    image.mime !== 'image/gif' &&
    bytes.length <= MAX_VISION_IMAGE_BYTES &&
    Math.max(image.width ?? 0, image.height ?? 0) <= 4096
  )
    return raw
  if (!options.decode)
    throw new Error('This image needs local raster conversion; the host decoder is unavailable.')
  const result = await options.decode({
    mime: image.mime,
    base64: raw.base64,
    maxDimension: 2048,
    maxBytes: MAX_VISION_IMAGE_BYTES,
  })
  const decoded = Buffer.from(result.base64, 'base64')
  const checked = inspectImageFile('decoded.png', decoded)
  if (
    !checked ||
    decoded.length > MAX_VISION_IMAGE_BYTES ||
    !result.width ||
    !result.height ||
    result.width > 2048 ||
    result.height > 2048
  )
    throw new Error('Local image conversion did not produce a valid bounded PNG.')
  return {
    mime: 'image/png',
    base64: result.base64,
    width: result.width,
    height: result.height,
    converted: true,
  }
}

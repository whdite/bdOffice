import type { AgentImage, AgentMessage, AgentToolResult, ToolExecution } from './types'

const MAX_IMAGE_CHARS = Math.ceil((2 * 1024 * 1024 * 4) / 3)
export function boundedToolImages(images: AgentImage[] | undefined): AgentImage[] {
  if (!Array.isArray(images)) return []
  return images
    .slice(0, 1)
    .filter(
      (image) =>
        !!image &&
        /^image\/(png|jpeg|webp)$/.test(image.mime) &&
        typeof image.base64 === 'string' &&
        image.base64.length > 0 &&
        image.base64.length <= MAX_IMAGE_CHARS,
    )
    .map((image) => ({ mime: image.mime, base64: image.base64 }))
}
export function withoutToolImages<T extends AgentToolResult | ToolExecution>(value: T): T {
  if (!value.images) return value
  const { images: _images, ...rest } = value
  if ('name' in rest && fileImage(String(rest.name)))
    return { ...rest, output: detached(rest.output) } as T
  return rest as T
}
export function durableMessages(messages: readonly AgentMessage[]): AgentMessage[] {
  return messages.map((message) =>
    message.role === 'tool'
      ? { ...message, results: message.results.map(withoutToolImages) }
      : message,
  )
}
function fileImage(name: string) {
  return [
    'workspace.read_file',
    'workspace.get_file',
    'context.read_file',
    'pptx.render',
    'pptx.render_slide',
  ].includes(name)
}
function detached(output: string) {
  try {
    const v = JSON.parse(output)
    if (v && typeof v === 'object')
      return JSON.stringify({
        ...v,
        visual: 'unavailable',
        observation: 'Pixels are no longer attached. Re-read to inspect.',
      })
  } catch {
    /* Plain text */
  }
  return output
}
/** Screen coordinates expire immediately. File observations have a shared, bounded budget. */
export function appendToolImages(
  history: AgentMessage[],
  execution: ToolExecution,
  partial?: AgentToolResult[],
  name = 'computer.observe',
): { images?: AgentImage[]; output?: string } {
  const images = boundedToolImages(execution.images)
  if (!images.length)
    return execution.images?.length && fileImage(name) ? { output: detached(execution.output) } : {}
  let count = 8,
    space = MAX_IMAGE_CHARS * 4,
    screen = !fileImage(name)
  if (!screen) {
    count--
    space -= images[0]!.base64.length
  }
  const retain = (results: AgentToolResult[], old: boolean) => {
    for (let i = results.length - 1; i >= 0; i--) {
      const r = results[i]!
      if (!r.images?.length) continue
      if (fileImage(r.name)) {
        const size = r.images.reduce((n, img) => n + img.base64.length, 0)
        if (!old && count >= r.images.length && size <= space) {
          space -= size
          count -= r.images.length
          continue
        }
      } else if (!screen && !old) {
        screen = true
        continue
      }
      results[i] = withoutToolImages(r)
    }
  }
  if (partial) retain(partial, false)
  let old = false
  for (let i = history.length - 1; i >= 0; i--) {
    const m = history[i]!
    if (m.role === 'user') old = true
    if (m.role === 'tool') retain(m.results, old)
  }
  return { images }
}

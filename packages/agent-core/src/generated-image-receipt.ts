import type { AgentToolCall, ToolExecution } from './types'
import type { ToolEffect } from './tool-capability'

const witnesses = new WeakMap<AgentToolCall, (asset: string) => Promise<void>>()
export const IMAGE_VARIATION = {
  type: 'integer',
  minimum: 1,
  description:
    'Use 1, 2, etc. for distinct images explicitly requested with identical prompts. Keep the same variation for retries and placement.',
}
export async function withImageWitness(
  call: AgentToolCall,
  record: (asset: string) => Promise<void>,
  run: () => ToolExecution | Promise<ToolExecution>,
) {
  witnesses.set(call, record)
  try {
    return await run()
  } finally {
    witnesses.delete(call)
  }
}

/** Renderer hint only; the main-process reader also verifies the private directory and realpath. */
export function isGeneratedAssetUrl(value: string): boolean {
  try {
    const url = new URL(value)
    return (
      url.protocol === 'file:' &&
      !url.host &&
      !url.search &&
      !url.hash &&
      /\/genoffice-ai-images\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\.(?:png|jpg|gif|webp)$/i.test(
        url.pathname,
      )
    )
  } catch {
    return false
  }
}

/** A generation request and placing its output are different effects. Preserve the asset if
 * placement is interrupted, so a corrective turn need only inspect/insert the existing image. */
export async function finishImageTool(
  call: AgentToolCall,
  image: { url?: string; error?: string; requestEffect?: ToolEffect },
  summary: string,
  use: (url: string) => ToolExecution | Promise<ToolExecution>,
): Promise<ToolExecution & { mutated: boolean }> {
  if (!image.url) {
    const externalEffect = image.requestEffect ?? 'unknown'
    const error = image.error ?? 'Image generation failed.'
    return {
      isError: true,
      mutated: false,
      effect: 'not_applied',
      externalEffect,
      summary,
      output:
        externalEffect === 'unknown'
          ? error +
            '\nUpstream delivery is unconfirmed. Do not generate again. Continue independent work and report the missing receipt.'
          : error,
    }
  }
  const asset = image.url.length <= 8192 ? image.url : undefined
  if (asset) {
    try {
      await witnesses.get(call)?.(asset)
    } catch {
      return {
        isError: true,
        mutated: false,
        effect: 'not_applied',
        externalEffect: 'applied',
        generatedAsset: asset,
        summary,
        output:
          'Image generated. Recording its receipt was interrupted before placement. Reuse: ' +
          asset,
      }
    }
  }
  let placement: ToolExecution
  try {
    placement = await use(image.url)
  } catch {
    placement = {
      isError: true,
      summary,
      output: 'Image placement did not return a receipt. Inspect the document before inserting.',
      effect: 'unknown',
    }
  }
  return {
    ...placement,
    mutated: !!placement.mutated,
    externalEffect: 'applied',
    effect: placement.effect ?? (placement.mutated ? 'applied' : 'not_applied'),
    ...(asset ? { generatedAsset: asset } : {}),
    output: placement.isError
      ? placement.output +
        '\nThe image was already generated. Do not regenerate.' +
        (asset ? ' Reuse: ' + asset : '')
      : placement.output,
  }
}

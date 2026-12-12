/**
 * Post-generation layout QC: each generated page gets one focused pass. Vision-capable
 * models receive screenshot + element inventory; text-only models receive deterministic
 * geometry evidence only. Runs in its own AgentLoop per page (fresh context, so the QC
 * cost doesn't ride on the main conversation), orchestrated by AiPanel.
 */
import {
  AgentLoop,
  type AgentImage,
  type AgentSkill,
  type AgentTransport,
} from '@genoffice/agent-core'
import { endpointSupportsVision, type AiSettings } from '@genoffice/ai-provider/browser'
import { auditSlideLayout } from '@genoffice/pipelines/slides/layout-audit'
import { createSlidesSkill, formatSlideDump, type DeckAccess } from './slides-skill'
import qcVisualPrompt from './prompts/qc-visual.md?raw'
import qcGeometryPrompt from './prompts/qc-geometry.md?raw'
import { redactionCount } from './redact-view'
import type { RenderSlide } from '@genoffice/pptx-render'

/** Strict legacy signature (boxes only); kept for tests/callers inspecting pure box invariance. */
export function qcDesignSignature(slide: RenderSlide): string {
  return JSON.stringify(slide, (key, value) =>
    ['box', 'id', 'durableId'].includes(key) ? undefined : value,
  )
}

/**
 * Content-integrity signature for automatic QC: locks element count, types, visible text,
 * table cells, chart series, and picture media refs while allowing box, fontSize, contrast,
 * fill/stroke visibility, and z-order repairs on the exact same elements.
 */
export function qcContentSignature(slide: RenderSlide): string {
  const summarizeNode = (node: Record<string, unknown>): Record<string, unknown> => {
    const out: Record<string, unknown> = {
      sourceId: node.sourceId,
      type: node.type,
    }
    const text = node.text as
      | {
          lines?: Array<{ runs?: Array<{ text?: string }> }>
          paragraphs?: Array<{ runs?: Array<{ text?: string }> }>
        }
      | undefined
    if (text?.lines) {
      out.text = text.lines.map((l) => (l.runs ?? []).map((r) => r.text ?? '').join('')).join('\n')
    } else if (text?.paragraphs) {
      out.text = text.paragraphs
        .map((p) => (p.runs ?? []).map((r) => r.text ?? '').join(''))
        .join('\n')
    }
    if (typeof node.mediaRef === 'string') out.mediaRef = node.mediaRef
    if (typeof node.url === 'string') out.url = node.url
    if (node.table) {
      const tbl = node.table as {
        rows?: Array<{ cells?: Array<{ text?: { lines?: Array<{ runs?: Array<{ text?: string }> }> } }> }>
      }
      out.table = (tbl.rows ?? []).map((row) =>
        (row.cells ?? []).map((cell) =>
          (cell.text?.lines ?? [])
            .map((l) => (l.runs ?? []).map((r) => r.text ?? '').join(''))
            .join('\n'),
        ),
      )
    }
    if (node.chart) out.chart = node.chart
    if (Array.isArray(node.children)) {
      out.children = (node.children as Record<string, unknown>[]).map(summarizeNode)
    }
    return out
  }
  const nodes = ((slide.nodes ?? []) as unknown as Record<string, unknown>[])
    .map(summarizeNode)
    .sort((a, b) => String(a.sourceId ?? '').localeCompare(String(b.sourceId ?? '')))
  return JSON.stringify({
    widthPx: slide.widthPx,
    heightPx: slide.heightPx,
    nodes,
  })
}

/** Kill switch: localStorage 'ai-slides-qc' = '0' disables the automatic pass */
/**
 * Whether a rendered picture of this slide may go to the model.
 *
 * A screenshot is the one outbound path no text projection can reach: the
 * renderer tints a withheld run rather than replacing it, so the words are in
 * the bitmap. There is no mask for that — a picture has no spans to cover — so
 * a slide that withholds anything gets no picture at all.
 */
export function screenshotAllowed(slide: { nodes: unknown[] }): boolean {
  return redactionCount(slide as Parameters<typeof redactionCount>[0]) === 0
}

/**
 * What to say instead of attaching a picture.
 *
 * Said rather than omitted: a model told nothing assumes it is looking at the
 * rendering, and reasons about text it cannot see.
 */
export const NO_SCREENSHOT_NOTE =
  'No image of this slide: it contains text withheld from you, and a picture is not something the withholding can cover. Work from the element inventory.'

export function isQcEnabled(): boolean {
  return localStorage.getItem('ai-slides-qc') !== '0'
}

/** Cost ceiling per generation run — beyond this the tail pages are skipped (reported to the user) */
export const QC_MAX_PAGES = 20

/**
 * Whether a rendered picture of this slide may go to the model.
 *
 * A custom endpoint answers from its own declaration (compat.vision, or a
 * per-model override); everything else keeps the provider capability plus the
 * shipped text-only model list. Unknown providers are treated as text-only:
 * omitting an image is safer than a user-visible 400.
 */
export function settingsSupportVision(
  settings: Pick<AiSettings, 'provider' | 'providers' | 'accountProvider'>,
): boolean {
  return endpointSupportsVision(settings)
}

/** Custom/OpenAI-compatible endpoints can still reject images despite optimistic metadata. */
export function isUnsupportedImageInputError(error: string): boolean {
  return /(?:does not support|doesn't support|unsupported).{0,40}(?:image|vision)|(?:image|vision).{0,40}(?:not supported|unsupported)/i.test(
    error,
  )
}

/**
 * Pages produced by a landGeneratedPages/regenerateSlide call, as 0-based indexes.
 * replace lands a whole new deck; append starts at appendedFrom; insert_at/replace_at touch one page.
 */
export function generatedPageRange(
  mode: 'replace' | 'append' | 'insert_at' | 'replace_at',
  r: { pages?: number; appendedFrom?: number; insertedIndex?: number },
): number[] {
  const total = r.pages ?? 0
  switch (mode) {
    case 'replace':
      return Array.from({ length: total }, (_, i) => i)
    case 'append': {
      const from = r.appendedFrom ?? 0
      return Array.from({ length: Math.max(0, total - from) }, (_, i) => from + i)
    }
    case 'insert_at':
    case 'replace_at':
      return typeof r.insertedIndex === 'number' ? [r.insertedIndex] : []
  }
}

/**
 * Fold one landing's pages into the run's pending-QC set.
 * replace discards earlier pendings (whole new deck); insert_at shifts pendings at/after
 * the insertion point before adding it, keeping indexes valid.
 */
export function mergeQcPages(
  prev: number[],
  mode: 'replace' | 'append' | 'insert_at' | 'replace_at',
  r: { pages?: number; appendedFrom?: number; insertedIndex?: number },
): number[] {
  const range = generatedPageRange(mode, r)
  const sortDedupe = (pages: number[]) => [...new Set(pages)].sort((a, b) => a - b)
  switch (mode) {
    case 'replace':
      return range
    case 'append':
    case 'replace_at':
      return sortDedupe([...prev, ...range])
    case 'insert_at': {
      const at = r.insertedIndex
      if (typeof at !== 'number') return prev
      return sortDedupe([...prev.map((p) => (p >= at ? p + 1 : p)), at])
    }
  }
}

/** Only the two tools the QC pass needs: fresh geometry reads + atomic layout scripts */
const QC_TOOL_ALLOWLIST = new Set(['read_slide', 'execute_slide_script'])

export interface QcPageResult {
  /** page still exists and the pass ran */
  ok: boolean
  /** at least one mutating tool call was applied */
  edited: boolean
  /** model's final one-liner ('OK' when clean) */
  reply: string
  /** deterministic audit issue counts before/after (rollback signal: after > before) */
  preIssues: number
  postIssues: number
  error?: string
  constraintViolation?: boolean
}

export interface QcPageOptions {
  access: DeckAccess
  transport: AgentTransport
  pageIndex: number
  /** pixelRatio-1 PNG of the page's current rendering; null runs a geometry-only pass */
  screenshot: AgentImage | null
  systemSuffix?: () => string
  signal?: AbortSignal
  userInstruction?: string
}

/** Wrap createSlidesSkill with the appropriate QC prompt and two-tool allowlist (executor shared). */
export function createSlideFixSkill(access: DeckAccess, hasScreenshot = true): AgentSkill {
  const full = createSlidesSkill({ ...access, qcMode: hasScreenshot ? 'visual' : 'geometry' })
  return {
    id: 'slides-qc',
    systemPrompt: hasScreenshot ? qcVisualPrompt : qcGeometryPrompt,
    tools: full.tools.filter((tool) => QC_TOOL_ALLOWLIST.has(tool.name)),
    executeTool: full.executeTool,
  }
}

function buildQcInstruction(
  pageIndex: number,
  dump: string,
  issues: string[],
  hasScreenshot: boolean,
  userInstruction?: string,
): string {
  const auditStr = issues.length
    ? hasScreenshot
      ? `Deterministic layout & visual audit flags:\n${issues.map((s) => `- ${s}`).join('\n')}\n(Use the screenshot as ground truth; fix every confirmed overflow, overlap, occlusion, or contrast defect.)`
      : `Deterministic layout audit flags:\n${issues.map((s) => `- ${s}`).join('\n')}\n(Only make changes supported by these findings and the inventory; no screenshot is available.)`
    : 'The deterministic audit found no geometry defects — inspect the screenshot for subtle contrast, alignment, spacing, or z-order defects.'
  const rendering = hasScreenshot
    ? 'The attached image is its current rendering (and execute_slide_script returns a fresh post-edit screenshot so you can verify your fix).'
    : 'No image is attached; inspect only the inventory and deterministic audit.'
  const task = hasScreenshot
    ? 'Inspect the screenshot, fix objective layout, overflow, z-order occlusion, and unreadable contrast defects, and verify the post-edit screenshot before concluding.'
    : 'Fix only objective geometry, overflow, and z-order defects established by the audit and inventory.'
  return `Slide ${pageIndex + 1} (slideIndex ${pageIndex}) was just auto-generated. ${rendering}

Element inventory:
${dump}

${auditStr}

${task}

Original user requirement (preserve every explicit constraint):
${userInstruction?.slice(0, 16000) || '(No additional instruction supplied.)'}
Automatic QC preserves all text copy, data, element count, and deck theme identity. You may adjust boxes, fontSize, alignment, z-order (reorder), and unreadable fill/text contrast when clearly broken, but never rewrite copy, swap font families, or add/remove elements.`
}

/**
 * One page, one focused QC run. The caller owns history batching (rollback via
 * aiSnapshotRestore) and deciding what to do with the result.
 */
export function qcSlidePage(opts: QcPageOptions): Promise<QcPageResult> {
  const { access, transport, pageIndex, screenshot, systemSuffix, signal } = opts
  if (signal?.aborted)
    return Promise.resolve({
      ok: false,
      edited: false,
      reply: '',
      preIssues: 0,
      postIssues: 0,
      error: 'Stopped by the user',
    })
  const slide = access.getSlides()[pageIndex]
  if (!slide) {
    return Promise.resolve({
      ok: false,
      edited: false,
      reply: '',
      preIssues: 0,
      postIssues: 0,
      error: `slideIndex ${pageIndex} out of range`,
    })
  }
  const prePictureSize = access.pictureSizes?.(slide)
  const preIssues = auditSlideLayout(slide, undefined, prePictureSize ? { pictureSize: prePictureSize } : {})
  const contentBefore = qcContentSignature(slide)
  // A text-only model has no additional evidence to inspect when the deterministic
  // audit is already clean. Avoid an unnecessary request and any chance of speculative edits.
  if (!screenshot && preIssues.length === 0) {
    return Promise.resolve({
      ok: true,
      edited: false,
      reply: 'OK',
      preIssues: 0,
      postIssues: 0,
    })
  }
  const instruction = buildQcInstruction(
    pageIndex,
    formatSlideDump(slide),
    preIssues,
    screenshot !== null,
    opts.userInstruction,
  )

  return new Promise((resolve) => {
    let edited = false
    const finish = (r: { reply: string; error?: string }) => {
      signal?.removeEventListener('abort', onAbort)
      const after = access.getSlides()[pageIndex]
      const postPictureSize = after ? access.pictureSizes?.(after) : undefined
      resolve({
        ok: true,
        edited,
        reply: r.reply.trim(),
        preIssues: preIssues.length,
        postIssues: after
          ? auditSlideLayout(after, undefined, postPictureSize ? { pictureSize: postPictureSize } : {})
              .length
          : 0,
        ...(r.error !== undefined ? { error: r.error } : {}),
        constraintViolation: after ? qcContentSignature(after) !== contentBefore : true,
      })
    }
    const loop = new AgentLoop({
      transport,
      editorHarness: 'slides',
      skill: createSlideFixSkill(access, screenshot !== null),
      // audit feedback inside execute_slide_script output drives at most a couple of fix rounds
      maxTurns: 6,
      ...(systemSuffix ? { systemSuffix } : {}),
      events: {
        onToolExecuted: ({ execution }) => {
          if (execution.mutated) edited = true
        },
        onDone: ({ text }) => finish({ reply: text }),
        onError: (error) => finish({ reply: '', error }),
      },
    })
    const onAbort = () => loop.cancel()
    signal?.addEventListener('abort', onAbort, { once: true })
    if (signal?.aborted) {
      finish({ reply: '', error: 'Stopped by the user' })
      return
    }
    loop.run(instruction, screenshot ? [screenshot] : undefined)
  })
}

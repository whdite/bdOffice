import type { AgentToolCall } from '@genoffice/agent-core'
import type { TaskTargetVersion } from '../../shared/assistant-task-api'
import { observeDocument } from '../workspace-agent/change-evidence'
import { sameTaskTarget, type DocumentObservation } from './document-observation'
import { createHash } from 'node:crypto'
import { parseRange } from '@genoffice/xlsx-gateway/domain/cell-address'
import { readGeneratedImage } from '@genoffice/electron-utils/generated-images'

export type EffectReadback =
  | { kind: 'create' }
  | { kind: 'save' }
  | { kind: 'image-placement'; sha256?: string; beforeCount?: number }
  | { kind: 'cell'; sheet: string; address: string; hash: string; formula: boolean }
  | {
      kind: 'chart'
      sheet: string
      range: string
      titleHash: string
      chartType: string
      previousIds: string[]
    }
const valueHash = (value: string) => createHash('sha256').update(value).digest('hex')

function inlineBytes(value: unknown) {
  if (typeof value !== 'string' || value.length > 28 * 1024 * 1024) return
  const header = /^data:image\/(?:png|jpeg|gif|webp);base64,/i.exec(value)
  return header ? Buffer.from(value.slice(header[0].length), 'base64') : undefined
}
function placedImageCount(doc: DocumentObservation, hash: string): number | undefined {
  if (
    !doc.liveSnapshot ||
    doc.version.type !== 'docx' ||
    !doc.snapshot ||
    doc.snapshot.bytesBase64.length > 24 * 1024 * 1024
  )
    return
  try {
    const body = JSON.parse(Buffer.from(doc.snapshot.bytesBase64, 'base64').toString('utf8'))
    if (!Array.isArray(body.content)) return
    let count = 0
    const walk = (n: { attrs?: Record<string, unknown>; content?: unknown[] }) => {
      const data = [n.attrs?.src, n.attrs?.dataUrl, n.attrs?.imageDataUrl]
        .map(inlineBytes)
        .find(Boolean)
      if (data && createHash('sha256').update(data).digest('hex') === hash) count++
      for (const child of n.content ?? []) walk(child as typeof n)
    }
    walk(body)
    return count
  } catch {
    return
  }
}
export function imagePlacementProof(before: DocumentObservation, asset: string): EffectReadback {
  const bytes =
    inlineBytes(asset) ?? (asset.startsWith('file:') ? readGeneratedImage(asset)?.bytes : undefined)
  if (bytes) {
    const sha256 = createHash('sha256').update(bytes).digest('hex'),
      beforeCount = placedImageCount(before, sha256)
    if (beforeCount !== undefined) return { kind: 'image-placement', sha256, beforeCount }
  }
  return { kind: 'image-placement' }
}

function chartIds(
  doc: DocumentObservation,
  proof: { sheet: string; range: string; titleHash: string; chartType: string },
): string[] | undefined {
  if (!doc.liveSnapshot || !doc.snapshot || doc.snapshot.bytesBase64.length > 24 * 1024 * 1024)
    return
  try {
    const book = JSON.parse(Buffer.from(doc.snapshot.bytesBase64, 'base64').toString('utf8'))
    const expected = parseRange(proof.range)
    const ids: string[] = []
    for (const d of book.bigdogDrawings ?? []) {
      if (
        d.kind !== 'chart' ||
        book.sheets[d.sheetId]?.name !== proof.sheet ||
        valueHash(d.chart?.title ?? '') !== proof.titleHash
      )
        continue
      const type = d.chart.edits?.chartType ?? d.chart.types?.[0]
      if (
        type !== proof.chartType &&
        !(type === 'bar' && proof.chartType === 'column' && d.chart.barDirection === 'col')
      )
        continue
      const refs = (d.chart.series ?? [])
        .flatMap((s: { valuesRef?: string; categoriesRef?: string }) => [
          s.valuesRef,
          s.categoriesRef,
        ])
        .filter(Boolean) as string[]
      if (!refs.length) continue
      const bounds = refs.map((r) => parseRange(r.slice(r.lastIndexOf('!') + 1).replace(/\$/g, '')))
      if (
        Math.min(...bounds.map((b) => b.startColumn)) !== expected.startColumn ||
        Math.max(...bounds.map((b) => b.endColumn)) !== expected.endColumn ||
        Math.max(...bounds.map((b) => b.endRow)) !== expected.endRow ||
        bounds.some((b) => b.startRow < expected.startRow || b.startRow > expected.startRow + 1)
      )
        continue
      if (typeof d.id === 'string') ids.push(d.id)
    }
    return ids
  } catch {
    return
  }
}

/** Store only a verifiable postcondition; never persist arbitrary tool arguments or credentials. */
export function readbackFor(
  call: AgentToolCall,
  targets: DocumentObservation[],
): EffectReadback | undefined {
  if (targets.length !== 1 || !targets[0]!.version.complete) return
  const target = targets[0]!.version
  if (/^(?:docx|xlsx|pptx|md|html)\.create$/.test(call.name) && !target.exists)
    return { kind: 'create' }
  if (
    /^(?:office\.save|save_document|save_workbook|(?:docx|xlsx|pptx|md)\.save)$/.test(call.name) &&
    target.exists
  )
    return { kind: 'save' }
  if (call.name === 'xlsx.create_chart') {
    const { sheet, title, chartType } = call.input,
      range = call.input.range ?? call.input.dataRange
    if (
      typeof sheet !== 'string' ||
      typeof title !== 'string' ||
      typeof chartType !== 'string' ||
      typeof range !== 'string'
    )
      return
    const proof = {
      kind: 'chart' as const,
      sheet,
      range: range.toUpperCase(),
      titleHash: valueHash(title),
      chartType,
    }
    const previousIds = chartIds(targets[0]!, proof)
    if (previousIds && previousIds.length < 100) return { ...proof, previousIds }
    return
  }
  if (!['xlsx.edit', 'xlsx.write_range', 'xlsx.set_formula'].includes(call.name)) return
  const { sheet, range, formula, value } = call.input
  if (typeof sheet !== 'string' || typeof range !== 'string') return
  const address = range.replace(/\$/g, '').toUpperCase()
  if (!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(address)) return
  if (typeof formula === 'string')
    return {
      kind: 'cell',
      sheet,
      address,
      formula: true,
      hash: valueHash('=' + formula.replace(/^=/, '')),
    }
  if (
    !['string', 'number', 'boolean'].includes(typeof value) ||
    (typeof value === 'string' && value.startsWith('='))
  )
    return
  return { kind: 'cell', sheet, address, formula: false, hash: valueHash(String(value)) }
}

/** An observed postcondition can prevent a duplicate local action. An external request can never
 * be reconciled from an unchanged Office file. Unrelated revisions retain their write fences. */
export async function checkEffectReadback(
  proof: EffectReadback,
  before: TaskTargetVersion,
  current: DocumentObservation,
): Promise<'applied' | 'not_applied' | undefined> {
  const now = current.version
  if (!before.complete || !now.complete || before.path !== now.path) return
  if (proof.kind === 'image-placement') {
    if (sameTaskTarget(before, now)) return 'not_applied'
    if (
      before.editorIdentity &&
      before.editorIdentity === now.editorIdentity &&
      before.diskDigest === now.diskDigest &&
      proof.sha256 &&
      proof.beforeCount !== undefined &&
      placedImageCount(current, proof.sha256) === proof.beforeCount + 1
    )
      return 'applied'
    return
  }
  if (proof.kind === 'create') {
    if (!before.exists && !now.exists && !now.dirty) return 'not_applied'
    return
  }
  if (!now.exists || !before.exists) return
  if (proof.kind === 'save') {
    if (!now.dirty && before.modelDigest && before.modelDigest === now.diskDigest) return 'applied'
    if (
      !now.dirty &&
      before.editorIdentity &&
      before.editorIdentity === now.editorIdentity &&
      before.modelDigest === now.modelDigest &&
      current.witness?.complete &&
      current.witness.sha256 === now.diskDigest
    )
      return 'applied'
    if (!before.dirty && sameTaskTarget(before, now)) return 'not_applied'
    return
  }
  if (
    before.fileIdentity !== now.fileIdentity ||
    before.diskDigest !== now.diskDigest ||
    (before.editorIdentity && before.editorIdentity !== now.editorIdentity) ||
    !current.snapshot
  )
    return
  if (proof.kind === 'chart') {
    const ids = chartIds(current, proof)
    if (!ids) return
    if (
      ids.length === proof.previousIds.length + 1 &&
      proof.previousIds.every((id) => ids.includes(id))
    )
      return 'applied'
    if (sameTaskTarget(before, now)) return 'not_applied'
    return
  }
  const view = await observeDocument(current.snapshot, !!current.liveSnapshot)
  if (view.incomplete) return
  const cell = view.units.find(
    (u) =>
      u.location.kind === 'cell' &&
      u.location.sheet === proof.sheet &&
      u.location.range === proof.address,
  )
  if (cell && cell.text.startsWith('=') === proof.formula && valueHash(cell.text) === proof.hash)
    return 'applied'
  if (sameTaskTarget(before, now)) return 'not_applied'
}

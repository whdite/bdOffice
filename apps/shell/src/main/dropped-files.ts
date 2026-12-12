/// Payload handling for OS file drops (installDropOpenBridge in preloads).
/// Kept in its own module so the decision logic is unit-testable without
/// booting the whole shell main process.
import { partitionDropPayload } from '@genoffice/electron-utils'
import { basename } from 'node:path'

export type FileOpenReceipt = {
  status: 'opened' | 'failed' | 'cancelled' | 'pending'
  detail?: string
}

export interface DroppedFilesDeps {
  /** the normal File > Open pipeline; false = the path didn't open */
  openDocumentPath: (path: string) => boolean | Promise<FileOpenReceipt>
  /** bring the shell window forward (the drop may land in a detached editor) */
  revealShellWindow: () => void
  /** the shared warning box; receives a localized message */
  showWarning: (message: string) => void
  /** localized template for one-or-more unsupported extensions */
  unsupportedMessage: (exts: string[]) => string
}

/**
 * Open each openable path (last drop wins activation), reveal the shell if
 * anything opened, and surface one combined warning for known-but-unsupported
 * formats instead of letting them disappear silently.
 */
export async function handleDroppedFiles(raw: unknown, deps: DroppedFilesDeps): Promise<void> {
  const { supported, unsupportedExts, omitted } = partitionDropPayload(raw)
  const results = await Promise.all(
    supported.map(async (path) => {
      try {
        const result = await deps.openDocumentPath(path)
        return {
          path,
          ...(typeof result === 'boolean' ? { status: result ? 'opened' : 'failed' } : result),
        } as FileOpenReceipt & { path: string }
      } catch (error) {
        return { path, status: 'failed' as const, detail: String(error) }
      }
    }),
  )
  if (results.some((result) => result.status === 'opened' || result.status === 'pending'))
    deps.revealShellWindow()
  const messages = unsupportedExts.length ? [deps.unsupportedMessage(unsupportedExts)] : []
  if (omitted)
    messages.push(
      `Import limit: ${omitted} additional file(s) were not opened. Drop them in another batch.`,
    )
  for (const result of results) {
    if (result.status === 'failed')
      messages.push(`${basename(result.path)}: ${result.detail ?? 'Unable to open file.'}`)
    if (result.status === 'pending')
      messages.push(`${basename(result.path)}: still opening; no completed import yet.`)
  }
  if (messages.length) deps.showWarning(messages.join('\n'))
}

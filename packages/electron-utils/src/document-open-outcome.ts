/** An editor reports the result of its real native load, not merely creation of a tab. */
export const DOCUMENT_OPEN_OUTCOME_CHANNEL = 'app:document-open-outcome'
export type DocumentOpenOutcome = 'opened' | 'failed' | 'cancelled'
export interface DocumentOpenOutcomeReport {
  status: DocumentOpenOutcome
  detail?: string
}
let listener: ((webContentsId: number, result: DocumentOpenOutcomeReport) => void) | undefined

export function setDocumentOpenOutcomeListener(value: typeof listener): void {
  listener = value
}

export function reportDocumentOpenOutcome(
  webContentsId: number,
  status: DocumentOpenOutcome,
  detail?: string,
): void {
  listener?.(webContentsId, { status, ...(detail ? { detail: detail.slice(0, 1000) } : {}) })
}

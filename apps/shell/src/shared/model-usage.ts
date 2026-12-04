export interface ModelUsageRow {
  source: 'api' | 'account'
  provider: string
  model: string
  calls: number
  reported: number
  inputTokens: number | null
  outputTokens: number | null
}

export const MODEL_USAGE_DAYS = 30
export interface ExternalToolUsageRow {
  client: string
  calls: number
  failures: number
}
export interface LocalUsageSummary {
  models: ModelUsageRow[]
  externalTools: ExternalToolUsageRow[]
}

import { DatabaseSync } from 'node:sqlite'
import type { ModelUsageReceipt } from '@genoffice/ai-provider'
import {
  MODEL_USAGE_DAYS,
  type ExternalToolUsageRow,
  type LocalUsageSummary,
  type ModelUsageRow,
} from '../shared/model-usage'

function dayKey(date: Date): string {
  return [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, '0'),
    String(date.getDate()).padStart(2, '0'),
  ].join('-')
}

/** Daily aggregates only. The database has no request contents, URLs or credentials. */
export class ModelUsageStore {
  private readonly db: DatabaseSync
  constructor(
    file: string,
    private readonly now = () => new Date(),
  ) {
    this.db = new DatabaseSync(file)
    this.db.exec(`CREATE TABLE IF NOT EXISTS usage (
      day TEXT NOT NULL, source TEXT NOT NULL, provider TEXT NOT NULL, model TEXT NOT NULL,
      calls INTEGER NOT NULL, reported INTEGER NOT NULL, input_tokens INTEGER, output_tokens INTEGER,
      PRIMARY KEY(day,source,provider,model));
      CREATE TABLE IF NOT EXISTS external_tools(day TEXT NOT NULL,client TEXT NOT NULL,
      calls INTEGER NOT NULL,failures INTEGER NOT NULL,PRIMARY KEY(day,client))`)
  }
  record({ source, provider, model, usage }: ModelUsageReceipt): void {
    const count = (v: number | undefined) =>
      v !== undefined && Number.isSafeInteger(v) && v >= 0 ? v : null
    const input = count(usage?.inputTokens),
      output = count(usage?.outputTokens)
    this.db
      .prepare(
        `INSERT INTO usage VALUES(?,?,?,?,1,?,?,?)
      ON CONFLICT(day,source,provider,model) DO UPDATE SET
      calls=calls+1, reported=reported+excluded.reported,
      input_tokens=CASE WHEN excluded.input_tokens IS NULL THEN input_tokens ELSE COALESCE(input_tokens,0)+excluded.input_tokens END,
      output_tokens=CASE WHEN excluded.output_tokens IS NULL THEN output_tokens ELSE COALESCE(output_tokens,0)+excluded.output_tokens END`,
      )
      .run(
        dayKey(this.now()),
        source,
        provider,
        model,
        Number(input !== null || output !== null),
        input,
        output,
      )
  }
  recordExternalTool(clientName: string, success: boolean): void {
    const client = clientName.trim().slice(0, 100)
    this.db
      .prepare(
        `INSERT INTO external_tools VALUES(?,?,1,?)
      ON CONFLICT(day,client) DO UPDATE SET calls=calls+1,failures=failures+excluded.failures`,
      )
      .run(dayKey(this.now()), /\p{Cc}/u.test(client) ? '' : client, Number(!success))
  }
  summary(): LocalUsageSummary {
    const today = this.now(),
      start = new Date(today)
    start.setDate(start.getDate() - MODEL_USAGE_DAYS + 1)
    const range = [dayKey(start), dayKey(today)] as const
    const models = this.db
      .prepare(
        `SELECT source,provider,model,SUM(calls) AS calls,SUM(reported) AS reported,
      SUM(input_tokens) AS inputTokens,SUM(output_tokens) AS outputTokens FROM usage
      WHERE day BETWEEN ? AND ? GROUP BY source,provider,model ORDER BY calls DESC,provider,model`,
      )
      .all(...range) as unknown as ModelUsageRow[]
    const externalTools = this.db
      .prepare(
        `SELECT client,SUM(calls) AS calls,SUM(failures) AS failures FROM external_tools
      WHERE day BETWEEN ? AND ? GROUP BY client ORDER BY calls DESC,client`,
      )
      .all(...range) as unknown as ExternalToolUsageRow[]
    return { models, externalTools }
  }
  close(): void {
    this.db.close()
  }
}

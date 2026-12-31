import { z } from 'zod'

export const TRENDLINE_TYPES = ['linear', 'log', 'exp', 'power', 'poly', 'movingAvg'] as const
export const MAX_TRENDLINES = 12

// Keep the drawing vocabulary on disk and on the wire. Each entry is an
// editable native trendline on a series, never an extra series of Y values.
export const trendlineSchema = z
  .object({
    type: z.enum(TRENDLINE_TYPES),
    order: z.number().int().min(2).max(6).optional(),
    period: z.number().int().min(2).max(255).optional(),
    showEquation: z.boolean().optional(),
    showRSquared: z.boolean().optional(),
    intercept: z.number().finite().optional(),
    forward: z.number().finite().nonnegative().optional(),
    backward: z.number().finite().nonnegative().optional(),
  })
  .strict()
  .refine(
    (line) =>
      (line.order === undefined || line.type === 'poly') &&
      (line.period === undefined || line.type === 'movingAvg') &&
      (line.intercept === undefined || ['linear', 'poly', 'exp'].includes(line.type)) &&
      (line.type !== 'movingAvg' ||
        !(line.showEquation || line.showRSquared || line.forward || line.backward)),
    { message: 'Unsupported options for this trendline type.' },
  )
export const seriesTrendlinesSchema = z.array(trendlineSchema).max(MAX_TRENDLINES)
// A missing series key preserves its XML. An empty list explicitly removes
// that series' lines. Multiple trendlines on the same series are supported.
export const chartTrendlineEditsSchema = z
  .record(z.string().regex(/^(0|[1-9]\d{0,2})$/), seriesTrendlinesSchema)
  .refine((edits) => Object.keys(edits).length > 0 && Object.keys(edits).length <= 256)
export type ChartTrendline = z.infer<typeof trendlineSchema>
export type TrendlineEdits = z.infer<typeof chartTrendlineEditsSchema>

import { z } from 'zod'

export const cellScalarSchema = z.union([z.string(), z.number().finite(), z.boolean(), z.null()])

/// Per-page cap of the sidecar's find_cells (mirrors MAX_FIND_MATCHES).
export const MAX_FIND_CELLS_PAGE = 100_000

const findCellsCursorSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
  })
  .strict()

/// Excel-style Find executed in the sidecar over file cells (journal edits
/// are overlaid by the renderer). `resumeAt` is the inclusive position the
/// previous page's `nextCursor` reported.
export const workbookFindCellsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1).optional(),
    query: z.string().min(1).max(10_000),
    matchCase: z.boolean(),
    matchEntireCell: z.boolean(),
    lookIn: z.enum(['values', 'formulas', 'formulas_only', 'both']),
    wildcards: z.boolean(),
    resumeAt: findCellsCursorSchema.optional(),
    limit: z.number().int().min(1).max(MAX_FIND_CELLS_PAGE),
  })
  .strict()

export const workbookFindCellsResultSchema = z
  .object({
    matches: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            value: cellScalarSchema,
            valueText: z.string().nullable(),
            formulaText: z.string().optional(),
          })
          .strict(),
      )
      .max(MAX_FIND_CELLS_PAGE),
    complete: z.boolean(),
    nextCursor: findCellsCursorSchema.optional(),
    indexingComplete: z.boolean(),
  })
  .strict()

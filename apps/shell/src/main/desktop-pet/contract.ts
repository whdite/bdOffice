import { z } from 'zod'
import type { PetBoardCommand, PetCommand, PetPreferences } from '../../shared/desktop-pet-api'

const id = z.string().regex(/^[a-z0-9_-]{1,128}$/i)
const target = z.strictObject({ id, revision: z.number().int().nonnegative() })
const question = target.extend({ confirmationId: id })
export const petSettingsChange = z.strictObject({
  enabled: z.boolean().optional(),
  alerts: z.boolean().optional(),
  suggestions: z.boolean().optional(),
  wandering: z.boolean().optional(),
  size: z.enum(['small', 'medium', 'large']).optional(),
}) satisfies z.ZodType<Partial<PetPreferences>>

const command = z.union([
  z
    .strictObject({
      kind: z.literal('send'),
      requestId: z.string().uuid(),
      text: z.string().trim().min(1).max(12000),
      reply: question.optional(),
      independent: z.boolean().optional(),
      materialId: id.optional(),
    })
    .refine((data) => !data.reply || (!data.independent && !data.materialId)),
  z.strictObject({
    kind: z.literal('capture'),
    source: z.enum(['clipboard', 'document', 'selection']),
  }),
  z.strictObject({ kind: z.literal('quote'), text: z.string().trim().min(1).max(8000) }),
  z.strictObject({ kind: z.enum(['clearMaterial', 'acceptSuggestion', 'dismissSuggestion']), id }),
  z.strictObject({
    kind: z.literal('permission'),
    target: question,
    permissionId: id,
    decision: z.enum(['allow-once', 'allow-round', 'deny']),
  }),
  z.strictObject({ kind: z.literal('cancel'), target, attempt: z.number().int().nonnegative() }),
  z.strictObject({ kind: z.literal('resume'), target }),
  z.strictObject({ kind: z.literal('artifact'), target, artifactId: id }),
  z.strictObject({ kind: z.enum(['showNotice', 'dismissNotice', 'removeFile']), id }),
  z.strictObject({
    kind: z.enum(['new', 'openHome', 'openBot', 'chooseFiles', 'settings', 'retryLoad']),
  }),
])
export function parsePetCommand(value: unknown): PetCommand {
  const parsed = command.safeParse(value)
  if (!parsed.success) throw new Error('pet_invalid_request')
  return parsed.data
}

export const petDroppedPaths = z
  .array(
    z
      .string()
      .min(1)
      .max(4096)
      .refine((value) => !value.includes('\0')),
  )
  .min(1)
  .max(16)

export const petBoardCommand = z.union([
  z.strictObject({ kind: z.literal('list') }),
  z.strictObject({
    kind: z.literal('add'),
    requestId: z.string().uuid(),
    title: z.string().trim().min(1).max(180),
    remindAt: z.number().int().positive().max(8_640_000_000_000_000).optional(),
  }),
  z.strictObject({
    kind: z.enum(['self', 'complete']),
    itemId: id,
    revision: z.number().int().nonnegative(),
    requestId: z.string().uuid(),
  }),
]) satisfies z.ZodType<PetBoardCommand>

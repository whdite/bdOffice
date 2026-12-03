import { createHash } from 'node:crypto'
import { z } from 'zod'

export const PROTOCOL_VERSION = 1
export const RECEIPT_METRICS_META = 'io.bigdogoffice/receipt-metrics'
/** Older paired clients validate a closed v1 receipt shape. Keep their tool payload and retry key identical. */
export function receiptForClient<T extends { effects?: unknown }>(
  receipt: T | null,
  includeEffects: boolean,
) {
  if (!receipt || includeEffects || !receipt.effects) return receipt
  const { effects: _effects, ...base } = receipt
  return base
}
export const id = z
  .string()
  .min(1)
  .max(256)
  // eslint-disable-next-line no-control-regex -- platform IDs cannot contain ASCII protocol delimiters.
  .refine((s) => !/[\x00-\x1f\x7f]/u.test(s))
export const sha256 = z.string().regex(/^[0-9a-f]{64}$/)
export const fileName = z
  .string()
  .min(1)
  .max(180)
  .refine(
    (value) =>
      // eslint-disable-next-line no-control-regex -- reserve Windows path characters and control codes.
      !/[<>:"/\\|?*\x00-\x1f]/u.test(value) &&
      !/[. ]$/u.test(value) &&
      !/^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/iu.test(value),
    'A portable file name is required',
  )
export const text = z.string().trim().min(1).max(32_000)
export const projectFile = z
  .string()
  .min(1)
  .max(512)
  .refine((path) => {
    const segments = path.split(/[\\/]/u)
    return (
      segments.every(
        (s) =>
          fileName.safeParse(s).success &&
          !s.startsWith('.') &&
          !['node_modules', '大狗委托'].includes(s),
      ) && /\.(?:docx|xlsx|xlsm|pptx|pdf|md|html|csv)$/iu.test(path)
    )
  }, 'A project-relative Office file is required')
export const addressSchema = z
  .object({
    tenant: id,
    connection: id,
    chat: id,
    thread: id.optional(),
  })
  .strict()
export type Address = z.infer<typeof addressSchema>

export const bindingSchema = z
  .object({
    id,
    projectId: id,
    label: z.string().trim().min(1).max(120),
    address: addressSchema.omit({ thread: true }),
    // An empty list explicitly authorizes admitted members of this chat. Approval is always actor-bound.
    senders: z.array(id).max(500),
    enabled: z.boolean(),
    destinations: z.array(id).max(32).optional(),
  })
  .strict()
export type Binding = z.infer<typeof bindingSchema>

export const artifactSchema = z
  .object({
    name: fileName,
    bytes: z.number().int().nonnegative().safe(),
    sha256,
  })
  .strict()
export type Artifact = z.infer<typeof artifactSchema>
export const originSchema = addressSchema
  .extend({
    messageId: id,
    sender: id,
    replyTo: id.optional(),
  })
  .strict()
export type Origin = z.infer<typeof originSchema>
export const attachmentSchema = z.object({ ref: id, name: fileName }).strict()

export const gatewayEventSchema = z.discriminatedUnion('kind', [
  z
    .object({
      kind: z.literal('message'),
      key: id,
      bindingId: id,
      origin: originSchema,
      text: z.string().max(32_000),
      attachments: z.array(attachmentSchema),
      edited: z.boolean().optional(),
      capturedAt: z.number().int().nonnegative().safe().optional(),
    })
    .strict()
    .refine((e) => Boolean(e.text.trim() || e.attachments.length), 'Empty message'),
  z
    .object({
      kind: z.literal('attachment'),
      key: id,
      bindingId: id,
      origin: originSchema,
      sourceEventKey: id,
      ref: id,
      result: z.discriminatedUnion('state', [
        z.object({ state: z.literal('ready'), artifact: artifactSchema }).strict(),
        z.object({ state: z.literal('unavailable'), reason: text }).strict(),
      ]),
    })
    .strict(),
])
export type GatewayEvent = z.infer<typeof gatewayEventSchema>
export type MessageEvent = Extract<GatewayEvent, { kind: 'message' }>

export const planSchema = z
  .object({
    goal: text,
    criteria: z.array(z.string().trim().min(1).max(2048)).max(32),
    result: z.enum(['answer', 'editor_change', 'saved_artifact']),
    delivery: z.enum(['answer', 'files', 'none']),
    outputs: z.array(fileName).max(32),
    templates: z.record(fileName, fileName).optional(),
    recipient: z.string().trim().max(256).nullable().optional(),
    versionPolicy: z.enum(['verified', 'latest']).optional(),
    projectFiles: z.array(projectFile).max(32).optional(),
  })
  .strict()
  .refine(
    (p) => p.delivery !== 'files' || p.result === 'saved_artifact',
    'Delivery requires a saved artifact',
  )
  .refine((p) => p.result !== 'saved_artifact' || p.outputs.length > 0, 'Name the expected files')
  .refine(
    (p) => new Set(p.outputs.map((n) => n.toLowerCase())).size === p.outputs.length,
    'Duplicate output name',
  )
  .refine(
    (p) => Object.keys(p.templates ?? {}).every((name) => p.outputs.includes(name)),
    'Unknown output template',
  )
export type OfficePlan = z.infer<typeof planSchema>
export const officeSubmitSchema = z
  .object({
    bindingId: id,
    parentTaskId: id,
    briefRevision: z.number().int().positive().safe(),
    requestId: id,
    brief: z.string().min(1).max(100_000).optional(),
    briefArtifact: artifactSchema.optional(),
    plan: planSchema,
    inputs: z.array(artifactSchema),
  })
  .strict()
export type OfficeSubmit = z.infer<typeof officeSubmitSchema>
export const officeQuerySchema = z
  .object({
    bindingId: id,
    taskId: id.optional(),
    requestId: id.optional(),
    afterCursor: z.number().int().nonnegative().safe().optional(),
    checkCurrent: z.boolean().optional(),
  })
  .strict()
  .refine(
    (q) => Number(!!q.taskId) + Number(!!q.requestId) === 1,
    'Supply one office task or request ID',
  )
export type OfficeQuery = z.infer<typeof officeQuerySchema>
export const officeControlSchema = z
  .object({
    bindingId: id,
    taskId: id,
    requestId: id,
    expectedRevision: z.number().int().nonnegative().safe(),
    action: z.enum(['pause', 'resume', 'cancel', 'retry', 'answer', 'allow', 'deny', 'reconcile']),
    decisionId: id.optional(),
    answer: text.optional(),
    continueAfterReview: z.boolean().optional(),
    allowRound: z.boolean().optional(),
  })
  .strict()
  .superRefine((v, ctx) => {
    if (
      (['answer', 'allow', 'deny', 'reconcile'].includes(v.action) && !v.decisionId) ||
      (v.allowRound && v.action !== 'allow') ||
      (v.action === 'answer' && !v.answer)
    )
      ctx.addIssue({ code: 'custom', message: 'A bound decision and its answer are required' })
  })
export type OfficeControl = z.infer<typeof officeControlSchema>
export const officeStateSchema = z.enum([
  'queued',
  'preparing',
  'running',
  'verifying',
  'waiting_device',
  'waiting_resource',
  'waiting_user',
  'pausing',
  'paused',
  'cancelling',
  'interrupted',
  'completed',
  'cancelled',
  'failed',
])
export const decisionSchema = z
  .object({
    id,
    kind: z.enum(['clarification', 'approval', 'conflict']),
    allowRound: z.boolean().optional(),
    text: z.string().max(4096),
  })
  .strict()
export const receiptSchema = z
  .object({
    taskId: id,
    briefRevision: z.number().int().positive().optional(),
    duplicate: z.boolean().optional(),
    revision: z.number().int().nonnegative().safe(),
    state: officeStateSchema,
    reason: z.string().max(2048).optional(),
    decision: decisionSchema.optional(),
    controlStatus: z.enum(['applied', 'superseded']).optional(),
    effects: z
      .object({
        confirmed: z.int().nonnegative(),
        duplicates: z.int().nonnegative(),
        recovered: z.int().nonnegative(),
        pending: z.int().nonnegative(),
        unattributed: z.int().nonnegative(),
        toolMs: z.int().nonnegative().optional(),
        modelMs: z.int().nonnegative().optional(),
        unmeasuredModelCalls: z.int().nonnegative().optional(),
      })
      .strict()
      .optional(),
    answer: z.string().max(32_000).optional(),
    artifacts: z.array(artifactSchema.extend({ evidence: id })).max(64),
    observed: z
      .array(
        z.object({
          name: fileName,
          state: z.enum(['same', 'changed', 'dirty', 'missing']),
          artifact: artifactSchema.optional(),
        }),
      )
      .optional(),
    modelTurns: z.number().int().nonnegative().optional(),
    activeMs: z.number().int().nonnegative().optional(),
    cursor: z.number().int().nonnegative().safe().optional(),
    resyncRequired: z.boolean().optional(),
    events: z
      .array(
        z.object({
          cursor: z.number().int().nonnegative(),
          type: id,
          summary: z.string().max(4096),
        }),
      )
      .max(200)
      .optional(),
  })
  .strict()
export type OfficeReceipt = z.infer<typeof receiptSchema>

export const partSchema = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('text'), text, notice: z.boolean() }).strict(),
  z.object({ kind: z.literal('file'), artifact: artifactSchema }).strict(),
])
export type DeliveryPart = z.infer<typeof partSchema>
export const sendSchema = z
  .object({
    bindingId: id,
    deliveryId: id,
    parentTaskId: id,
    briefRevision: z.number().int().positive(),
    address: addressSchema,
    replyTo: id,
    part: partSchema,
    targetBindingId: id.optional(),
  })
  .strict()
export type SendCommand = z.infer<typeof sendSchema>
export const deliveryReceiptSchema = z
  .object({
    deliveryId: id,
    state: z.enum(['started', 'confirmed', 'not_applied', 'unknown']),
    platformId: id.optional(),
    reason: z.string().max(2048).optional(),
    retryable: z.boolean().optional(),
    transportMs: z.number().int().nonnegative().safe().optional(),
    effects: z
      .object({
        confirmed: z.int().nonnegative(),
        duplicates: z.int().nonnegative(),
        unattributed: z.int().nonnegative(),
      })
      .strict()
      .optional(),
  })
  .strict()
export type DeliveryReceipt = z.infer<typeof deliveryReceiptSchema>

export function digest(value: unknown): string {
  function sorted(x: unknown): unknown {
    if (Array.isArray(x)) return x.map(sorted)
    if (x !== null && typeof x === 'object')
      return Object.fromEntries(
        Object.entries(x)
          .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
          .map(([k, v]) => [k, sorted(v)]),
      )
    return x
  }
  return createHash('sha256')
    .update(JSON.stringify(sorted(value)))
    .digest('hex')
}
export function roomKey(address: Address): string {
  return digest([address.tenant, address.connection, address.chat])
}
export function messageKey(origin: Address, messageId: string): string {
  return digest([roomKey(origin), messageId])
}

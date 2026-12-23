import { z } from 'zod'
import {
  officeWorkflow,
  workflowFields,
  workflowRequired,
} from '@genoffice/agent-core/office-workflows'

/** Keep common fields small on the wire. Both hosts enforce the full shared
 * schema (including array limits and cross-field constraints) before any I/O. */
export function workflowShape(name: string): Record<string, z.ZodType> {
  const spec = officeWorkflow(name)
  if (!spec) throw Error('Unknown office workflow')
  const shape: Record<string, z.ZodType> = {}
  const required = workflowRequired(spec)
  for (const [key, field] of Object.entries(workflowFields(spec))) {
    const base =
      field.type === 'array'
        ? z.array(z.string())
        : field.type === 'boolean'
          ? z.boolean()
          : field.type === 'integer'
            ? z.number().int()
            : field.enum
              ? z.enum(field.enum as [string, ...string[]])
              : z.string()
    const typed = required.includes(key) ? base : base.optional()
    shape[key] = ['reference', 'aliases', 'formula', 'sheet', 'exclude'].includes(key)
      ? typed.describe(field.description)
      : typed
  }
  return shape
}

import { capabilityForExtension, fileCapability } from '@genoffice/file-parse/file-types'

/** Compatibility facade: all callers use the shared capability catalogue. */
export function workspaceTypeForExtension(extension: string) {
  const kind = capabilityForExtension(extension).kind
  return kind === 'unknown' ? undefined : kind
}

/** Inbound Bot files are only the formats the host can validate and use. */
export function attachmentFileType(name: string) {
  const capability = fileCapability(name)
  return capability.botAttachment ? capability.kind : undefined
}

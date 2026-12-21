/** Native WPS export uses the corresponding OOXML intermediate, never a renamed file. */
export const WPS_INTERCHANGE = { wps: 'docx', et: 'xlsx', dps: 'pptx' } as const
export type WpsFormat = keyof typeof WPS_INTERCHANGE
export const WPS_EXPORTS: Readonly<Record<string, readonly WpsFormat[]>> = {
  docx: ['wps'],
  xlsx: ['et'],
  pptx: ['dps'],
  pdf: ['wps', 'et', 'dps'],
  md: ['wps'],
  markdown: ['wps'],
  html: ['wps'],
  htm: ['wps'],
}
export function isWpsFormat(target: string): target is WpsFormat {
  return Object.hasOwn(WPS_INTERCHANGE, target)
}
export function wpsTargets(source: string): readonly WpsFormat[] {
  return Object.hasOwn(WPS_EXPORTS, source) ? WPS_EXPORTS[source]! : []
}

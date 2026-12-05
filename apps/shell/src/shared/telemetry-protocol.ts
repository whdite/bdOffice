/** First-party desktop telemetry protocol, version 1. Only these categories
 * cross the network. Installation secrets and raw errors never do. */
export const TELEMETRY_SCHEMA = 1 as const
export const TELEMETRY_PLATFORMS = ['windows', 'macos', 'linux', 'other'] as const
export const TELEMETRY_ARCHES = ['x64', 'arm64', 'ia32', 'arm', 'other'] as const
export const TELEMETRY_CPUS = [
  'intel-core-i3',
  'intel-core-i5',
  'intel-core-i7',
  'intel-core-i9',
  'intel-core-ultra',
  'intel-xeon',
  'intel-other',
  'amd-ryzen-3',
  'amd-ryzen-5',
  'amd-ryzen-7',
  'amd-ryzen-9',
  'amd-epyc',
  'amd-other',
  'apple-m1',
  'apple-m2',
  'apple-m3',
  'apple-m4',
  'apple-m-other',
  'arm-other',
  'other',
] as const
export const TELEMETRY_CORES = ['1-2', '3-4', '5-8', '9-16', '17-32', '33+'] as const
export const TELEMETRY_MEMORY = ['<=4', '5-8', '9-16', '17-32', '33-64', '65-128', '129+'] as const
export const TELEMETRY_ERROR_CODES = [
  'main_exception',
  'renderer_crash',
  'renderer_oom',
  'renderer_exit',
  'gpu_exit',
  'child_exit',
  'agent_run_failed',
  'update_check_failed',
] as const
export type TelemetryErrorCode = (typeof TELEMETRY_ERROR_CODES)[number]
export interface TelemetryDevice {
  platform: (typeof TELEMETRY_PLATFORMS)[number]
  /** Coarse OS generation, not a build number or complete release string. */
  osGeneration: string
  arch: (typeof TELEMETRY_ARCHES)[number]
  cpu: (typeof TELEMETRY_CPUS)[number]
  cores: (typeof TELEMETRY_CORES)[number]
  memory: (typeof TELEMETRY_MEMORY)[number]
}
export interface VersionTelemetry {
  schema: 1
  kind: 'version'
  version: string
  /** Derived from a random local installation secret and this version only. */
  installation: string
  device: TelemetryDevice
}
export interface LaunchTelemetry {
  schema: 1
  kind: 'launch'
  version: string
  /** Separate opt-in pseudonym, scoped to a version. */
  participant: string
  eventId: string
  device: TelemetryDevice
  /** System regional preference, not IP geolocation. ZZ means unknown. */
  region: string
  errors: Partial<Record<TelemetryErrorCode, number>>
}
export type DesktopTelemetryPacket = VersionTelemetry | LaunchTelemetry
export interface TelemetryStatus {
  noticeRequired: boolean
  noticeAccepted: boolean
  experienceEnabled: boolean
  reportingBuild: boolean
}

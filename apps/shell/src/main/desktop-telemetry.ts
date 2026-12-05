import { createHash, randomBytes, randomUUID } from 'node:crypto'
import { arch, cpus, platform, release, totalmem } from 'node:os'
import { readAppSettings, writeAppSettings } from './app-settings'
import {
  TELEMETRY_ARCHES,
  TELEMETRY_ERROR_CODES,
  type TelemetryDevice,
  type TelemetryErrorCode,
  type TelemetryStatus,
  type DesktopTelemetryPacket,
} from '../shared/telemetry-protocol'

const DAY = 86_400_000
const VERSION_RE = /^[0-9][0-9A-Za-z.+-]{0,39}$/
const SECRET_RE = /^[a-f0-9]{64}$/
type ErrorDay = { day: number; code: TelemetryErrorCode; count: number }
type State = {
  noticeAccepted: boolean
  experienceEnabled: boolean
  installationSecret?: string
  participantSecret?: string
  receipts: string[]
  errors: ErrorDay[]
}
export interface HardwareSnapshot {
  platform: string
  arch: string
  systemVersion: string
  cpuModel: string
  logicalCores: number
  memoryBytes: number
}

/** Convert raw OS API values immediately to small optimization buckets. No
 * serial number, hostname, user account, disk ID, MAC or full CPU model. */
export function deviceBuckets(raw: HardwareSnapshot): TelemetryDevice {
  const p =
    raw.platform === 'win32'
      ? 'windows'
      : raw.platform === 'darwin'
        ? 'macos'
        : raw.platform === 'linux'
          ? 'linux'
          : 'other'
  const parts = raw.systemVersion.match(/\d+/g)?.map(Number) ?? []
  const major = parts[0] ?? 0
  const osGeneration =
    p === 'windows'
      ? major === 10
        ? (parts[2] ?? 0) >= 22000
          ? 'windows-11'
          : 'windows-10'
        : major === 6
          ? 'windows-legacy'
          : 'windows-other'
      : p === 'macos' && major >= 10 && major <= 99
        ? `macos-${major}`
        : p === 'linux' && major >= 2 && major <= 99
          ? `linux-${major}`
          : `${p}-other`
  const model = raw.cpuModel.toLowerCase()
  let cpu: TelemetryDevice['cpu'] = 'other'
  if (/apple\s*m[1-9]/.test(model)) {
    const m = /apple\s*m([1-9])/.exec(model)?.[1]
    cpu =
      m === '1'
        ? 'apple-m1'
        : m === '2'
          ? 'apple-m2'
          : m === '3'
            ? 'apple-m3'
            : m === '4'
              ? 'apple-m4'
              : 'apple-m-other'
  } else if (/intel/.test(model)) {
    const core = /\bi([3579])[-\s]/.exec(model)?.[1]
    cpu = /ultra/.test(model)
      ? 'intel-core-ultra'
      : core === '3'
        ? 'intel-core-i3'
        : core === '5'
          ? 'intel-core-i5'
          : core === '7'
            ? 'intel-core-i7'
            : core === '9'
              ? 'intel-core-i9'
              : /xeon/.test(model)
                ? 'intel-xeon'
                : 'intel-other'
  } else if (/amd|ryzen|epyc/.test(model)) {
    const ryzen = /ryzen\s+([3579])/.exec(model)?.[1]
    cpu =
      ryzen === '3'
        ? 'amd-ryzen-3'
        : ryzen === '5'
          ? 'amd-ryzen-5'
          : ryzen === '7'
            ? 'amd-ryzen-7'
            : ryzen === '9'
              ? 'amd-ryzen-9'
              : /epyc/.test(model)
                ? 'amd-epyc'
                : 'amd-other'
  } else if (raw.arch === 'arm' || raw.arch === 'arm64') cpu = 'arm-other'
  const n = Number.isFinite(raw.logicalCores) ? Math.max(1, Math.trunc(raw.logicalCores)) : 1
  const cores =
    n <= 2 ? '1-2' : n <= 4 ? '3-4' : n <= 8 ? '5-8' : n <= 16 ? '9-16' : n <= 32 ? '17-32' : '33+'
  const gb = Number.isFinite(raw.memoryBytes)
    ? Math.max(1, Math.ceil(raw.memoryBytes / 1024 ** 3))
    : 1
  const memory =
    gb <= 4
      ? '<=4'
      : gb <= 8
        ? '5-8'
        : gb <= 16
          ? '9-16'
          : gb <= 32
            ? '17-32'
            : gb <= 64
              ? '33-64'
              : gb <= 128
                ? '65-128'
                : '129+'
  return {
    platform: p,
    osGeneration,
    arch: (TELEMETRY_ARCHES as readonly string[]).includes(raw.arch)
      ? (raw.arch as TelemetryDevice['arch'])
      : 'other',
    cpu,
    cores,
    memory,
  }
}
export function collectDeviceBuckets(systemVersion = release()): TelemetryDevice {
  const processors = cpus()
  return deviceBuckets({
    platform: platform(),
    arch: arch(),
    systemVersion,
    cpuModel: processors[0]?.model ?? '',
    logicalCores: processors.length,
    memoryBytes: totalmem(),
  })
}
export function versionPseudonym(
  secret: string,
  version: string,
  purpose: 'installation' | 'participant',
) {
  return createHash('sha256').update(`bigdog:${purpose}:v1\0${version}\0${secret}`).digest('hex')
}
export function regionFromLocale(value: unknown) {
  return typeof value === 'string' && /^[a-z]{2}$/i.test(value) ? value.toUpperCase() : 'ZZ'
}
const newSecret = () => randomBytes(32).toString('hex')
function normalizeState(raw: Record<string, unknown>, day: number): State {
  const noticeAccepted = raw.noticeAccepted === true
  const experienceEnabled = noticeAccepted && raw.experienceEnabled === true
  const secret = (v: unknown) => (typeof v === 'string' && SECRET_RE.test(v) ? v : undefined)
  const receipts = Array.isArray(raw.receipts)
    ? [
        ...new Set(
          raw.receipts.filter((v): v is string => typeof v === 'string' && VERSION_RE.test(v)),
        ),
      ].slice(-256)
    : []
  const errors: ErrorDay[] = []
  if (experienceEnabled && Array.isArray(raw.errors))
    for (const e of raw.errors) {
      if (!e || typeof e !== 'object') continue
      const row = e as ErrorDay
      if (
        Number.isInteger(row.day) &&
        row.day >= day - 6 &&
        row.day <= day &&
        TELEMETRY_ERROR_CODES.includes(row.code) &&
        Number.isInteger(row.count) &&
        row.count > 0
      )
        errors.push({ day: row.day, code: row.code, count: Math.min(100, row.count) })
    }
  return {
    noticeAccepted,
    experienceEnabled,
    installationSecret: noticeAccepted ? secret(raw.installationSecret) : undefined,
    participantSecret: experienceEnabled ? secret(raw.participantSecret) : undefined,
    receipts,
    errors: errors.slice(-56),
  }
}
export interface DesktopTelemetryOptions {
  statePath: string
  version: string
  reportingBuild: boolean
  showNotice?: boolean
  device: () => TelemetryDevice
  region: () => string
  post: (packet: DesktopTelemetryPacket, signal: AbortSignal) => Promise<boolean>
  now?: () => number
}
/** The baseline receipt and optional consent are independent. Before the
 * notice is acknowledged, no installation identifier is created or sent. */
export class DesktopTelemetry {
  private state: State
  private versionAttempted = false
  private launchAttempted = false
  private optionalAbort?: AbortController
  private profile?: TelemetryDevice
  private pending = new Set<Promise<void>>()
  constructor(private options: DesktopTelemetryOptions) {
    this.state = normalizeState(readAppSettings(options.statePath), this.day())
  }
  private day() {
    return Math.floor((this.options.now?.() ?? Date.now()) / DAY)
  }
  status(): TelemetryStatus {
    return {
      noticeRequired: !this.state.noticeAccepted && this.options.showNotice !== false,
      noticeAccepted: this.state.noticeAccepted,
      experienceEnabled: this.state.experienceEnabled,
      reportingBuild: this.options.reportingBuild,
    }
  }
  private save(next: State) {
    writeAppSettings(this.options.statePath, {
      schema: 1,
      ...next,
      installationSecret: next.installationSecret ?? null,
      participantSecret: next.participantSecret ?? null,
    })
    this.state = next
  }
  acceptNotice(experience: boolean): boolean {
    if (this.state.noticeAccepted) return this.setExperience(experience)
    try {
      this.save({
        ...this.state,
        noticeAccepted: true,
        experienceEnabled: experience,
        installationSecret: newSecret(),
        participantSecret: experience ? newSecret() : undefined,
        errors: [],
      })
      this.start()
      return true
    } catch {
      return false
    }
  }
  setExperience(enabled: boolean): boolean {
    if (!this.state.noticeAccepted) return false
    if (this.state.experienceEnabled === enabled) return true
    try {
      this.save({
        ...this.state,
        experienceEnabled: enabled,
        participantSecret: enabled ? newSecret() : undefined,
        errors: [],
      })
      if (!enabled) this.optionalAbort?.abort()
      else this.start()
      return true
    } catch {
      return false
    }
  }
  recordError(code: TelemetryErrorCode) {
    if (
      !this.options.reportingBuild ||
      !this.state.experienceEnabled ||
      !TELEMETRY_ERROR_CODES.includes(code)
    )
      return
    const day = this.day(),
      errors = this.state.errors
        .filter((e) => e.day >= day - 6 && e.day <= day)
        .map((e) => ({ ...e }))
    const existing = errors.find((e) => e.day === day && e.code === code)
    if (existing) {
      if (existing.count >= 100) return
      existing.count++
    } else errors.push({ day, code, count: 1 })
    try {
      this.save({ ...this.state, errors })
    } catch {
      /* diagnostics cannot interrupt use */
    }
  }
  private run(task: () => Promise<void>) {
    const p = Promise.resolve()
      .then(task)
      .catch(() => {})
    this.pending.add(p)
    void p.finally(() => this.pending.delete(p))
  }
  start() {
    if (
      !this.options.reportingBuild ||
      !this.state.noticeAccepted ||
      !VERSION_RE.test(this.options.version)
    )
      return
    // If the state was manually damaged, persist new secrets before attempting
    // any network operation. Never fall back to an unpersisted device identity.
    if (
      !this.state.installationSecret ||
      (this.state.experienceEnabled && !this.state.participantSecret)
    ) {
      try {
        this.save({
          ...this.state,
          installationSecret: this.state.installationSecret ?? newSecret(),
          participantSecret: this.state.experienceEnabled
            ? (this.state.participantSecret ?? newSecret())
            : undefined,
        })
      } catch {
        return
      }
    }
    try {
      this.profile ??= this.options.device()
    } catch {
      return
    }
    if (!this.versionAttempted && !this.state.receipts.includes(this.options.version)) {
      this.versionAttempted = true
      this.run(async () => {
        const packet: DesktopTelemetryPacket = {
          schema: 1,
          kind: 'version',
          version: this.options.version,
          installation: versionPseudonym(
            this.state.installationSecret!,
            this.options.version,
            'installation',
          ),
          device: this.profile!,
        }
        if (await this.options.post(packet, AbortSignal.timeout(6000)))
          this.save({
            ...this.state,
            receipts: [...new Set([...this.state.receipts, this.options.version])].slice(-256),
          })
      })
    }
    if (this.state.experienceEnabled && !this.launchAttempted) {
      this.launchAttempted = true
      const secret = this.state.participantSecret!,
        snapshot = this.state.errors.filter((e) => e.day >= this.day() - 6).map((e) => ({ ...e }))
      const errors: Partial<Record<TelemetryErrorCode, number>> = {}
      for (const row of snapshot)
        errors[row.code] = Math.min(100, (errors[row.code] ?? 0) + row.count)
      const abort = new AbortController()
      this.optionalAbort = abort
      this.run(async () => {
        if (
          abort.signal.aborted ||
          !this.state.experienceEnabled ||
          this.state.participantSecret !== secret
        )
          return
        const packet: DesktopTelemetryPacket = {
          schema: 1,
          kind: 'launch',
          version: this.options.version,
          participant: versionPseudonym(secret, this.options.version, 'participant'),
          eventId: randomUUID(),
          device: this.profile!,
          region: regionFromLocale(this.options.region()),
          errors,
        }
        if (
          (await this.options.post(
            packet,
            AbortSignal.any([abort.signal, AbortSignal.timeout(6000)]),
          )) &&
          !abort.signal.aborted &&
          this.state.experienceEnabled &&
          this.state.participantSecret === secret
        ) {
          const remaining = this.state.errors
            .map((row) => ({
              ...row,
              count:
                row.count -
                (snapshot.find((e) => e.day === row.day && e.code === row.code)?.count ?? 0),
            }))
            .filter((e) => e.count > 0)
          this.save({ ...this.state, errors: remaining })
        }
      })
    }
  }
  /** Test/delivery seam; startup itself is never blocked on network reporting. */
  async idle() {
    await Promise.all([...this.pending])
  }
}
export function firstPartyTelemetryPost(endpoint: string) {
  return async (packet: DesktopTelemetryPacket, signal: AbortSignal) => {
    try {
      const response = await fetch(endpoint, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(packet),
        credentials: 'omit',
        cache: 'no-store',
        redirect: 'error',
        signal,
      })
      return response.status === 204
    } catch {
      return false
    }
  }
}

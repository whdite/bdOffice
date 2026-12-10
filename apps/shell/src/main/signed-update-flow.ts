import type { BigDogReleaseStatus } from '../shared/bigdog-release'
import type { UpdateChannel, UpdatePhase } from '../shared/update-api'
import { isNewerBigDogVersion } from './bigdog-releases'
import {
  downloadSignedWindowsUpdate,
  resolveSignedWindowsUpdate,
  reverifyReadySignedUpdate,
  SignedUpdateError,
  type SignedUpdateErrorCode,
  type ReadySignedWindowsUpdate,
} from './signed-windows-update'

export interface SignedUpdateSnapshot {
  version: string
  phase: UpdatePhase
  percent: number
  errorCode?: SignedUpdateErrorCode
}

interface Options {
  installedVersion: string
  userData: string
  channel: UpdateChannel
  changed(state: SignedUpdateSnapshot | null): void
  requestQuit(): void
  launch(file: string): Promise<void>
  launchFailed(): Promise<void>
  diagnostic?(code: SignedUpdateErrorCode, detail: string): void
  resolve?: typeof resolveSignedWindowsUpdate
  download?: typeof downloadSignedWindowsUpdate
  verify?: typeof reverifyReadySignedUpdate
}

/** One signed update job. The renderer has no path, URL, or installer argument. */
export class SignedUpdateFlow {
  private channel: UpdateChannel
  private state: SignedUpdateSnapshot | null = null
  private ready: ReadySignedWindowsUpdate | null = null
  private pending: ReadySignedWindowsUpdate | null = null
  private abort: AbortController | null = null
  private generation = 0
  private launching = false

  constructor(private readonly options: Options) {
    this.channel = options.channel
  }

  snapshot() {
    return this.state
  }
  hasPendingInstall() {
    return !!this.pending && !this.launching
  }

  private failure(error: unknown, fallback: SignedUpdateErrorCode) {
    const code = error instanceof SignedUpdateError ? error.code : fallback
    const detail = (error instanceof Error ? error.message : String(error))
      .replace(/https?:\/\/[^\s]+/giu, '[url]')
      .replace(/(?:bearer\s+|(?:token|secret|password|api[_-]?key)\s*[=:]\s*)\S+/giu, '[redacted]')
      .replace(/[\r\n]+/g, ' ').slice(0, 240)
    this.options.diagnostic?.(code, detail)
    this.patch({ phase: 'error', errorCode: code })
  }

  private patch(patch: Partial<SignedUpdateSnapshot>) {
    if (!this.state) return
    this.state = { ...this.state, ...patch }
    this.options.changed(this.state)
  }

  observe(status: BigDogReleaseStatus | null) {
    if (
      status?.phase !== 'available' ||
      !isNewerBigDogVersion(status.version, this.options.installedVersion, this.channel)
    )
      return
    if (this.state?.version === status.version) return
    // A newly published version cannot replace a download or an already
    // verified installer midway through the user's chosen upgrade.
    if (
      this.state &&
      ['downloading', 'verifying', 'downloaded', 'installing'].includes(this.state.phase)
    )
      return
    this.abort?.abort()
    this.generation++
    this.ready = null
    this.pending = null
    this.state = { version: status.version, phase: 'available', percent: 0 }
    this.options.changed(this.state)
  }

  setChannel(channel: UpdateChannel) {
    if (channel === this.channel) return
    this.channel = channel
    this.reset()
  }

  reset() {
    this.abort?.abort()
    this.abort = null
    this.generation++
    this.ready = null
    this.pending = null
    this.state = null
    this.options.changed(null)
  }

  stopDownload() {
    if (!this.pending) this.abort?.abort()
  }

  async download(): Promise<void> {
    const state = this.state
    if (!state || !['available', 'error'].includes(state.phase) || this.abort) return
    const generation = ++this.generation
    const controller = new AbortController()
    this.abort = controller
    const current = () => this.generation === generation && !controller.signal.aborted
    this.ready = null
    this.patch({ phase: 'verifying', percent: 0, errorCode: undefined })
    try {
      const update = await (this.options.resolve ?? resolveSignedWindowsUpdate)(
        state.version,
        this.options.installedVersion,
        this.channel,
        controller.signal,
      )
      if (!current()) return
      this.patch({ phase: 'downloading', percent: 0 })
      const ready = await (this.options.download ?? downloadSignedWindowsUpdate)(
        update,
        this.options.userData,
        controller.signal,
        (percent) => {
          if (current()) this.patch({ phase: 'downloading', percent })
        },
        () => {
          if (current()) this.patch({ phase: 'verifying' })
        },
      )
      if (!current()) return
      this.ready = ready
      this.patch({ phase: 'downloaded', percent: 100 })
    } catch (error) {
      if (current()) this.failure(error, 'download')
    } finally {
      if (this.abort === controller) this.abort = null
    }
  }

  async install(): Promise<void> {
    const ready = this.ready
    if (
      !ready ||
      this.state?.phase !== 'downloaded' ||
      this.abort ||
      this.pending ||
      !isNewerBigDogVersion(ready.update.version, this.options.installedVersion, this.channel)
    )
      return
    const generation = this.generation
    const controller = new AbortController()
    this.abort = controller
    this.patch({ phase: 'verifying', percent: 100 })
    try {
      await (this.options.verify ?? reverifyReadySignedUpdate)(ready, controller.signal)
      if (generation !== this.generation || controller.signal.aborted) return
      this.pending = ready
      this.patch({ phase: 'installing' })
      this.options.requestQuit()
    } catch (error) {
      if (generation === this.generation && !controller.signal.aborted) {
        this.pending = null
        this.failure(error, 'integrity')
      }
    } finally {
      if (this.abort === controller) this.abort = null
    }
  }

  /** An unsaved-document close guard cancelled the quit; never install later. */
  cancelInstall() {
    if (!this.pending || this.launching) return
    this.pending = null
    this.patch({ phase: 'downloaded', percent: 100, errorCode: undefined })
  }

  /** Called only after every document close guard and runtime shutdown passed. */
  async finishQuit(): Promise<void> {
    const ready = this.pending
    if (!ready || this.launching) return
    this.pending = null
    this.launching = true
    const generation = this.generation
    try {
      if (!isNewerBigDogVersion(ready.update.version, this.options.installedVersion, this.channel))
        throw new SignedUpdateError('integrity', 'Update no longer belongs to the selected channel')
      // Recheck again after the potentially long document save prompts.
      await (this.options.verify ?? reverifyReadySignedUpdate)(ready)
      if (generation !== this.generation) throw new SignedUpdateError('integrity', 'Update was invalidated before launch')
      await this.options.launch(ready.file)
    } catch (error) {
      this.failure(error, 'storage')
      await this.options.launchFailed()
    } finally {
      this.launching = false
    }
  }
}

import { createHash } from 'node:crypto'
import { blake2b } from '@noble/hashes/blake2.js'
import { createReadStream } from 'node:fs'
import { lstat, mkdir, open, realpath, rename, unlink, readdir, rmdir } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { setTimeout as delay } from 'node:timers/promises'
import {
  BIGDOG_RELEASES_URL,
  BIGDOG_WEBSITE_URL,
  bigDogReleasePage,
} from '../shared/bigdog-release'
import type { UpdateChannel } from '../shared/update-api'
import { assetResponse, isNewerBigDogVersion, readBounded } from './bigdog-releases'
import { verifyReleaseDigest, verifyReleaseManifest } from './release-manifest'

const PORTAL = new URL(BIGDOG_WEBSITE_URL).origin
const MAX_INSTALLER_BYTES = 2 * 1024 * 1024 * 1024
const METADATA_TIMEOUT_MS = 15_000
const IDLE_DOWNLOAD_MS = 35_000
const safeName = /^[A-Za-z0-9._-]+$/
const digestPattern = /^[a-f0-9]{64}$/

export type SignedUpdateErrorCode =
  'metadata' | 'installer_signature' | 'download' | 'integrity' | 'storage'
export class SignedUpdateError extends Error {
  constructor(
    readonly code: SignedUpdateErrorCode,
    message: string,
  ) {
    super(message)
  }
}

interface Artifact {
  name: string
  bytes: number
  sha256: string
}
interface Route {
  kind: 'portal' | 'github'
  installer: string
  signature: string
}
export interface SignedWindowsUpdate {
  version: string
  artifact: Artifact
  routes: readonly Route[]
}
export interface ReadySignedWindowsUpdate {
  readonly update: SignedWindowsUpdate
  readonly file: string
  readonly directory: string
  readonly signature: Buffer
}

function object(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : {}
}

function metadataUrl(kind: Route['kind'], version: string, name: string): string {
  return kind === 'portal'
    ? PORTAL + '/release-verification/' + version + '/' + name
    : BIGDOG_RELEASES_URL + '/download/v' + version + '/' + name
}

// A proxy resolved for the model provider need not be the system route for
// this host. On transport failure only, let Chromium evaluate system PAC for
// the actual portal URL. Keep credentials, redirects and custom protocols out.
async function portalRequest(url: string, init: RequestInit, systemRoute: boolean) {
  const target = new URL(url)
  if (target.origin !== PORTAL || target.username || target.password)
    throw new SignedUpdateError('integrity', 'Unexpected update origin')
  if (systemRoute) {
    const { app } = await import('electron')
    if (app?.isReady?.()) {
      const { net } = await import('electron')
      return net.fetch(url, {
        ...init,
        redirect: 'error',
        credentials: 'omit',
        cache: 'no-store',
        bypassCustomProtocolHandlers: true,
      })
    }
  }
  return fetch(url, { ...init, redirect: 'error' })
}

// Both attempts, including body reads, share the caller's hard deadline.
// Parsing, signature verification and mirror comparisons are never retried here.
async function retrySmallRead<T>(
  signal: AbortSignal,
  request: (scoped: AbortSignal, retry: boolean) => Promise<T>,
): Promise<T> {
  const attempt = (retry: boolean) => {
    signal.throwIfAborted()
    return request(AbortSignal.any([signal, AbortSignal.timeout(retry ? 8500 : 6000)]), retry)
  }
  try {
    return await attempt(false)
  } catch (error) {
    signal.throwIfAborted()
    if (error instanceof SignedUpdateError) throw error
    await delay(180, undefined, { signal })
    return attempt(true)
  }
}

async function portalRead<T>(
  url: string,
  signal: AbortSignal,
  read: (response: Response) => Promise<T>,
  method: 'GET' | 'HEAD' = 'GET',
): Promise<T> {
  return retrySmallRead(signal, async (scoped, retry) => {
    const response = await portalRequest(url, { signal: scoped, method }, retry)
    if (!response.ok) {
      await response.body?.cancel()
      if (response.status !== 408 && response.status < 500)
        throw new SignedUpdateError('metadata', 'Portal HTTP ' + response.status)
      throw new Error('Portal HTTP ' + response.status)
    }
    return read(response)
  })
}

async function metadataBytes(
  kind: Route['kind'],
  version: string,
  name: string,
  signal: AbortSignal,
  limit: number,
) {
  if (kind === 'portal')
    return portalRead(metadataUrl(kind, version, name), signal, (r) => readBounded(r, limit))
  return retrySmallRead(signal, async (scoped) => {
    const response = await assetResponse(version, name, 'GET', scoped)
    if (!response) throw new SignedUpdateError('metadata', 'GitHub release metadata unavailable')
    return readBounded(response, limit)
  })
}

/** Accept only the official unified Windows installer and its signed exact bytes. */
export function parseSignedWindowsManifest(
  bytes: Buffer,
  signature: Buffer,
  version: string,
  channel: UpdateChannel,
  kind: Route['kind'],
): { artifact: Artifact; route: Route } {
  const trustedKey = verifyReleaseManifest(bytes, signature, false)
  const manifest = object(JSON.parse(bytes.toString('utf8')))
  const name = 'BigDogOffice-' + version + '-windows-x64.exe'
  const githubUrl = metadataUrl('github', version, name)
  const expectedReleaseUrl =
    kind === 'github' ? bigDogReleasePage(version) : PORTAL + '/updates#downloads'
  if (
    manifest.schemaVersion !== 1 ||
    manifest.product !== 'BigDogOffice' ||
    manifest.version !== version ||
    manifest.tag !== 'v' + version ||
    manifest.edition !== undefined ||
    manifest.publicKey !== trustedKey ||
    manifest.releaseUrl !== expectedReleaseUrl ||
    !['stable', 'beta'].includes(String(manifest.channel)) ||
    (channel === 'stable' && manifest.channel !== 'stable') ||
    !Array.isArray(manifest.artifacts)
  )
    throw new SignedUpdateError('integrity', 'Invalid signed release manifest')
  const rows = manifest.artifacts
    .map(object)
    .filter(
      (row) =>
        row.name === name &&
        row.platform === 'windows' &&
        row.arch === 'x64' &&
        row.format === 'exe',
    )
  const item = rows[0]
  if (
    rows.length !== 1 ||
    !item ||
    typeof item.bytes !== 'number' ||
    !Number.isSafeInteger(item.bytes) ||
    item.bytes <= 0 ||
    item.bytes > MAX_INSTALLER_BYTES ||
    typeof item.sha256 !== 'string' ||
    !digestPattern.test(item.sha256) ||
    typeof item.url !== 'string' ||
    typeof item.signatureUrl !== 'string'
  )
    throw new SignedUpdateError('integrity', 'Invalid signed Windows artifact')
  if (kind === 'github') {
    if (item.url !== githubUrl || item.signatureUrl !== githubUrl + '.minisig')
      throw new SignedUpdateError('integrity', 'Unexpected GitHub artifact URL')
  } else {
    const url = new URL(item.url)
    if (
      url.origin !== PORTAL ||
      url.username ||
      url.password ||
      url.search ||
      url.hash ||
      !/^\/api\/files\/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(
        url.pathname,
      ) ||
      item.signatureUrl !== metadataUrl('portal', version, name + '.minisig')
    )
      throw new SignedUpdateError('integrity', 'Unexpected official mirror URL')
  }
  return {
    artifact: { name, bytes: item.bytes, sha256: item.sha256 },
    route: { kind, installer: item.url, signature: item.signatureUrl },
  }
}

/**
 * The monitor supplies a discovered version, not a renderer URL. Reverify
 * the signed manifest for that exact newer version. Portal and GitHub may be
 * used interchangeably only when the signed byte count and digest agree.
 */
export async function resolveSignedWindowsUpdate(
  version: string,
  installed: string,
  channel: UpdateChannel,
  signal: AbortSignal,
): Promise<SignedWindowsUpdate> {
  if (!isNewerBigDogVersion(version, installed, channel))
    throw new SignedUpdateError('metadata', 'Update must be a newer compatible release')
  const attempts = await Promise.allSettled(
    (['portal', 'github'] as const).map(async (kind) => {
      const pair = new AbortController()
      const scoped = AbortSignal.any([
        signal,
        pair.signal,
        AbortSignal.timeout(METADATA_TIMEOUT_MS),
      ])
      const [manifest, signature] = await Promise.all([
        metadataBytes(kind, version, 'release-manifest.json', scoped, 128 * 1024),
        metadataBytes(kind, version, 'release-manifest.json.minisig', scoped, 4096),
      ]).finally(() => pair.abort())
      try {
        return parseSignedWindowsManifest(manifest, signature, version, channel, kind)
      } catch {
        throw new SignedUpdateError('integrity', 'Signed release metadata failed verification')
      }
    }),
  )
  signal.throwIfAborted()
  const valid = attempts.flatMap((result) => (result.status === 'fulfilled' ? [result.value] : []))
  if (!valid.length) {
    if (
      attempts.some(
        (result) =>
          result.status === 'rejected' &&
          result.reason instanceof SignedUpdateError &&
          result.reason.code === 'integrity',
      )
    )
      throw new SignedUpdateError('integrity', 'No release manifest passed signature verification')
    throw new SignedUpdateError('metadata', 'No verified release manifest is available')
  }
  const artifact = valid[0]!.artifact
  if (
    valid.some(
      (row) => row.artifact.sha256 !== artifact.sha256 || row.artifact.bytes !== artifact.bytes,
    )
  )
    throw new SignedUpdateError('integrity', 'Signed release sources disagree')
  return { version, artifact, routes: valid.map((row) => row.route) }
}

/**
 * The official website publishes the same pinned, signed Windows artifact.
 * It is a discovery fallback, not an unsigned catalog or a new trust root.
 */
export async function checkOfficialPortalWindowsRelease(
  installed: string,
  channel: UpdateChannel,
  signal: AbortSignal,
): Promise<import('../shared/bigdog-release').BigDogReleaseStatus> {
  const bytes = await portalRead(PORTAL + '/api/releases', signal, (r) =>
    readBounded(r, 2 * 1024 * 1024),
  )
  const catalog = object(JSON.parse(bytes.toString('utf8')))
  if (!Array.isArray(catalog.releases))
    throw new SignedUpdateError('metadata', 'Invalid official release catalog')
  const candidates: Array<{ version: string; row: Record<string, unknown> }> = []
  let knownWindows = false
  let knownNewer = false
  for (const entry of catalog.releases.map(object)) {
    const version = entry.version
    if (
      typeof version !== 'string' ||
      !/^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/.test(version) ||
      !['stable', 'beta'].includes(String(entry.channel)) ||
      (channel === 'stable' && entry.channel !== 'stable') ||
      !Array.isArray(entry.assets)
    )
      continue
    const rows = entry.assets
      .map(object)
      .filter((row) => row.platform === 'windows' && row.arch === 'x64' && row.format === 'exe')
    if (!rows.length) continue
    knownWindows = true
    if (!isNewerBigDogVersion(version, installed, channel)) continue
    knownNewer = true
    if (rows.length === 1) candidates.push({ version, row: rows[0]! })
  }
  if (!knownWindows)
    throw new SignedUpdateError('metadata', 'No compatible Windows releases in the mirror')
  candidates.sort((a, b) =>
    isNewerBigDogVersion(a.version, b.version, 'beta')
      ? -1
      : isNewerBigDogVersion(b.version, a.version, 'beta')
        ? 1
        : 0,
  )
  for (const { version, row } of candidates.slice(0, 12)) {
    signal.throwIfAborted()
    try {
      const [manifest, signature] = await Promise.all([
        metadataBytes('portal', version, 'release-manifest.json', signal, 128 * 1024),
        metadataBytes('portal', version, 'release-manifest.json.minisig', signal, 4096),
      ])
      const { artifact, route } = parseSignedWindowsManifest(
        manifest,
        signature,
        version,
        channel,
        'portal',
      )
      if (
        row.file_name !== artifact.name ||
        row.size !== artifact.bytes ||
        row.sha256 !== artifact.sha256 ||
        row.downloadUrl !== new URL(route.installer).pathname
      )
        continue
      const [installer, sidecar] = await Promise.all([
        portalRead(route.installer, signal, async (r) => r, 'HEAD'),
        portalRead(route.signature, signal, async (r) => r, 'HEAD'),
      ])
      const length = installer.headers.get('content-length')
      const sigLength = sidecar.headers.get('content-length')
      await Promise.all([installer.body?.cancel(), sidecar.body?.cancel()])
      if (
        installer.status === 200 &&
        sidecar.status === 200 &&
        (length == null || Number(length) === artifact.bytes) &&
        (sigLength == null || (Number(sigLength) > 0 && Number(sigLength) <= 4096))
      )
        return { phase: 'available', version }
    } catch {
      signal.throwIfAborted()
    }
  }
  if (knownNewer)
    throw new SignedUpdateError(
      'integrity',
      'No newer mirror release passed signature and asset verification',
    )
  return { phase: 'current' }
}

async function fileInfo(file: string) {
  try {
    const info = await lstat(file)
    if (!info.isFile() || info.isSymbolicLink())
      throw new SignedUpdateError('storage', 'Unexpected update cache file')
    return info
  } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === 'ENOENT') return null
    throw error
  }
}

async function updateDirectory(userData: string, update: SignedWindowsUpdate): Promise<string> {
  const profile = await realpath(userData)
  const base = join(profile, 'signed-updates')
  await mkdir(base, { recursive: true })
  const baseStat = await lstat(base)
  if (
    !baseStat.isDirectory() ||
    baseStat.isSymbolicLink() ||
    dirname(await realpath(base)) !== profile
  )
    throw new SignedUpdateError('storage', 'Unsafe update cache directory')
  const root = await realpath(base)
  const directory = join(root, update.version + '-' + update.artifact.sha256.slice(0, 20))
  await mkdir(directory, { recursive: true })
  const stat = await lstat(directory)
  const canonical = await realpath(directory)
  if (!stat.isDirectory() || stat.isSymbolicLink() || dirname(canonical) !== root)
    throw new SignedUpdateError('storage', 'Unsafe update version directory')
  return canonical
}

function assertInstallerName(update: SignedWindowsUpdate) {
  if (
    !safeName.test(update.artifact.name) ||
    basename(update.artifact.name) !== update.artifact.name ||
    update.artifact.name !== 'BigDogOffice-' + update.version + '-windows-x64.exe' ||
    !digestPattern.test(update.artifact.sha256) ||
    !Number.isSafeInteger(update.artifact.bytes) ||
    update.artifact.bytes <= 0 ||
    update.artifact.bytes > MAX_INSTALLER_BYTES
  )
    throw new SignedUpdateError('integrity', 'Invalid update artifact identity')
}

/** Verify SHA-256 and the pinned detached Minisign signature using streaming hashes. */
async function verifyInstallerWithSignatures(
  file: string,
  artifact: Artifact,
  signatures: readonly Buffer[],
  signal?: AbortSignal,
): Promise<Buffer> {
  const info = await fileInfo(file)
  if (!info || info.size !== artifact.bytes)
    throw new SignedUpdateError('integrity', 'Installer length does not match its signed manifest')
  const sha = createHash('sha256'),
    blake = blake2b.create({ dkLen: 64 })
  let count = 0
  const stream = createReadStream(file, { highWaterMark: 1024 * 1024, signal })
  for await (const chunk of stream) {
    signal?.throwIfAborted()
    count += chunk.length
    if (count > artifact.bytes) throw new SignedUpdateError('integrity', 'Installer length changed')
    sha.update(chunk)
    blake.update(chunk)
  }
  if (count !== artifact.bytes || sha.digest('hex') !== artifact.sha256)
    throw new SignedUpdateError('integrity', 'Installer SHA-256 does not match the signed manifest')
  const digest = Buffer.from(blake.digest())
  for (const signature of signatures) {
    try {
      verifyReleaseDigest(digest, signature, false)
      return signature
    } catch {
      /* A second signed mirror may have an intact signature sidecar. */
    }
  }
  throw new SignedUpdateError('integrity', 'Installer signature verification failed')
}

export async function verifySignedInstaller(
  file: string,
  artifact: Artifact,
  signature: Buffer,
  signal?: AbortSignal,
): Promise<void> {
  await verifyInstallerWithSignatures(file, artifact, [signature], signal)
}

async function installerSignatures(
  update: SignedWindowsUpdate,
  signal: AbortSignal,
): Promise<Buffer[]> {
  const attempts = await Promise.allSettled(
    update.routes.map(async (route) => {
      const scoped = AbortSignal.any([signal, AbortSignal.timeout(METADATA_TIMEOUT_MS)])
      return metadataBytes(
        route.kind,
        update.version,
        update.artifact.name + '.minisig',
        scoped,
        4096,
      )
    }),
  )
  signal.throwIfAborted()
  const signatures = attempts.flatMap((result) =>
    result.status === 'fulfilled' ? [result.value] : [],
  )
  if (!signatures.length)
    throw new SignedUpdateError('installer_signature', 'Installer signature unavailable')
  return signatures
}

async function downloadAttempt(
  update: SignedWindowsUpdate,
  route: Route,
  part: string,
  signal: AbortSignal,
  progress: (percent: number) => void,
  systemRoute: boolean,
) {
  const artifact = update.artifact
  const existing = await fileInfo(part)
  let offset = existing?.size ?? 0
  if (offset === artifact.bytes) return
  if (offset > artifact.bytes) {
    await unlink(part)
    offset = 0
  }
  const timeout = new AbortController()
  const scoped = AbortSignal.any([signal, timeout.signal])
  let idle: ReturnType<typeof setTimeout> | undefined
  const arm = () => {
    clearTimeout(idle)
    idle = setTimeout(
      () => timeout.abort(new Error('Update download idle timeout')),
      IDLE_DOWNLOAD_MS,
    )
    idle.unref?.()
  }
  arm()
  let response: Response | null = null
  let reader: ReadableStreamDefaultReader<Uint8Array> | undefined
  let handle: Awaited<ReturnType<typeof open>> | undefined
  try {
    const headers: Record<string, string> = { 'Accept-Encoding': 'identity' }
    if (offset) headers.Range = 'bytes=' + offset + '-'
    response =
      route.kind === 'github'
        ? await assetResponse(update.version, artifact.name, 'GET', scoped, headers)
        : await portalRequest(route.installer, { signal: scoped, headers }, systemRoute)
    if (!response || !response.body || ![200, 206].includes(response.status))
      throw new SignedUpdateError('download', 'Installer download unavailable')
    if (
      response.headers.has('content-encoding') &&
      response.headers.get('content-encoding') !== 'identity'
    )
      throw new SignedUpdateError('download', 'Unexpected download encoding')
    let end = artifact.bytes - 1
    if (response.status === 206) {
      const match = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(response.headers.get('content-range') || '')
      if (
        !match ||
        Number(match[1]) !== offset ||
        Number(match[3]) !== artifact.bytes ||
        Number(match[2]) < offset ||
        Number(match[2]) >= artifact.bytes
      )
        throw new SignedUpdateError('download', 'Invalid update resume range')
      end = Number(match[2])
    } else offset = 0 // a source ignoring Range must replace, never append
    const length = response.headers.get('content-length')
    if (length != null && (!/^\d+$/.test(length) || Number(length) !== end - offset + 1))
      throw new SignedUpdateError('download', 'Unexpected installer response length')
    const partInfo = await fileInfo(part)
    handle = await open(part, partInfo ? 'r+' : 'wx')
    if (offset === 0) await handle.truncate(0)
    else if ((await handle.stat()).size !== offset)
      throw new SignedUpdateError('storage', 'Partial update changed during resume')
    reader = response.body.getReader()
    let position = offset
    progress(Math.min(99.9, (position / artifact.bytes) * 100))
    while (true) {
      const { done, value } = await reader.read()
      scoped.throwIfAborted()
      if (done) break
      arm()
      if (position + value.byteLength > end + 1)
        throw new SignedUpdateError('download', 'Installer response exceeded its declared range')
      let wrote = 0
      while (wrote < value.byteLength) {
        const result = await handle.write(value, wrote, value.byteLength - wrote, position + wrote)
        if (!result.bytesWritten)
          throw new SignedUpdateError('storage', 'Could not write the update cache')
        wrote += result.bytesWritten
      }
      position += value.byteLength
      progress(Math.min(99.9, (position / artifact.bytes) * 100))
    }
    await handle.sync()
    if (position !== end + 1)
      throw new SignedUpdateError('download', 'Installer response ended early')
  } finally {
    clearTimeout(idle)
    if (reader) {
      await reader.cancel().catch(() => {})
      reader.releaseLock()
    } else await response?.body?.cancel().catch(() => {})
    await handle?.close()
  }
}

export async function downloadSignedWindowsUpdate(
  update: SignedWindowsUpdate,
  userData: string,
  signal: AbortSignal,
  progress: (percent: number) => void,
  verifying: () => void,
): Promise<ReadySignedWindowsUpdate> {
  assertInstallerName(update)
  const directory = await updateDirectory(userData, update)
  const file = join(directory, update.artifact.name),
    part = file + '.part'
  const signatures = await installerSignatures(update, signal)
  // A verified cached installer can be reused after a restart. Never trust the
  // name or previous "downloaded" status without reading the signed bytes.
  if (await fileInfo(file)) {
    try {
      verifying()
      const signature = await verifyInstallerWithSignatures(
        file,
        update.artifact,
        signatures,
        signal,
      )
      return { update, file, directory, signature }
    } catch (error) {
      signal.throwIfAborted()
      if (!(error instanceof SignedUpdateError) || error.code !== 'integrity') throw error
      await unlink(file)
    }
  }
  let lastError: unknown
  for (const route of update.routes) {
    for (let attempt = 0; attempt < 2; attempt++) {
      signal.throwIfAborted()
      try {
        await downloadAttempt(update, route, part, signal, progress, attempt > 0)
        if ((await fileInfo(part))?.size === update.artifact.bytes) break
      } catch (error) {
        signal.throwIfAborted()
        if (['ENOSPC', 'EACCES', 'EPERM'].includes(String((error as NodeJS.ErrnoException)?.code)))
          throw new SignedUpdateError(
            'storage',
            'Update cache is not writable or has insufficient space',
          )
        if (error instanceof SignedUpdateError && error.code === 'storage') throw error
        lastError = error
      }
      if ((await fileInfo(part))?.size === update.artifact.bytes) break
      await delay(600, undefined, { signal })
    }
    if ((await fileInfo(part))?.size === update.artifact.bytes) break
  }
  signal.throwIfAborted()
  if ((await fileInfo(part))?.size !== update.artifact.bytes)
    throw new SignedUpdateError(
      'download',
      lastError instanceof Error ? lastError.message : 'Update download incomplete',
    )
  verifying()
  let signature: Buffer
  try {
    signature = await verifyInstallerWithSignatures(part, update.artifact, signatures, signal)
  } catch (error) {
    signal.throwIfAborted()
    if (error instanceof SignedUpdateError && error.code === 'integrity') await unlink(part)
    throw error
  }
  signal.throwIfAborted()
  // Only the completed, verified file receives the executable name.
  if (await fileInfo(file)) throw new SignedUpdateError('storage', 'Update cache changed')
  await rename(part, file)
  return { update, file, directory, signature }
}

/** Recheck cache ownership and signatures immediately before handing off to NSIS. */
export async function reverifyReadySignedUpdate(
  ready: ReadySignedWindowsUpdate,
  signal?: AbortSignal,
) {
  assertInstallerName(ready.update)
  if (
    resolve(ready.file) !== join(ready.directory, ready.update.artifact.name) ||
    (await realpath(ready.directory)) !== ready.directory
  )
    throw new SignedUpdateError('storage', 'Update staging path changed')
  await verifySignedInstaller(ready.file, ready.update.artifact, ready.signature, signal)
}

/** After a successful upgrade, remove only our own obsolete cached payloads.
 * Never recurse through profile directories or remove unrelated files. */
export async function pruneSignedUpdateCache(userData: string, installed: string): Promise<void> {
  if (!/^\d+\.\d+\.\d+(?:-[A-Za-z0-9.-]+)?$/.test(installed)) return
  try {
    const profile = await realpath(userData),
      base = join(profile, 'signed-updates')
    const stat = await lstat(base)
    if (!stat.isDirectory() || stat.isSymbolicLink() || dirname(await realpath(base)) !== profile)
      return
    const canonical = await realpath(base)
    for (const name of await readdir(canonical)) {
      const match = /^(\d+\.\d+\.\d+(?:-[A-Za-z0-9.-]+)?)-[a-f0-9]{20}$/.exec(name)
      if (!match || isNewerBigDogVersion(match[1]!, installed, 'beta')) continue
      const folder = join(canonical, name)
      const info = await lstat(folder).catch(() => null)
      if (!info?.isDirectory() || info.isSymbolicLink() || (await realpath(folder)) !== folder)
        continue
      const file = join(folder, 'BigDogOffice-' + match[1]! + '-windows-x64.exe')
      for (const known of [file, file + '.part']) {
        try {
          if (await fileInfo(known)) await unlink(known)
        } catch {
          /* locked or foreign */
        }
      }
      await rmdir(folder).catch(() => {}) // succeeds only if empty
    }
  } catch {
    /* no cache, or cleanup is not possible; never block app startup */
  }
}

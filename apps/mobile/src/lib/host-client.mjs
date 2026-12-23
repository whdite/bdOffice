import { newRequestId, normalizeHost } from './state.mjs'
/* global uni */

export class HostError extends Error {
  constructor(code) {
    super(code)
    this.code = code
  }
}
/** Credentials live only in this client instance. Never put them in URLs, logs or persistent storage. */
export class HostClient {
  epoch = 0
  base = ''
  token = ''
  deviceId = ''
  expiresAt = 0
  constructor(request, identity, durable) {
    this.request = request
    this.identity = identity
    this.durable = durable
  }
  disconnect() {
    this.epoch++
    this.token = ''
    this.deviceId = ''
    this.expiresAt = 0
  }
  // Swap only after resume authenticated the replacement channel. Old RPCs
  // carry the previous epoch and cannot update the new connection.
  adopt(other) {
    if (!other.hostId || !other.token || other.expiresAt <= Date.now())
      throw new HostError('NOT_CONNECTED')
    if (this.hostId && this.hostId !== other.hostId) throw new HostError('HOST_IDENTITY_CHANGED')
    this.disconnect()
    this.renewing = undefined
    this.base = other.base
    this.hostId = other.hostId
    this.deviceId = other.deviceId
    this.request = other.request
    this.token = other.token
    this.expiresAt = other.expiresAt
  }
  async pair(address, code, deviceName, confirmedWifiHost) {
    this.disconnect()
    this.base = normalizeHost(address)
    const epoch = this.epoch
    let proof
    if (this.identity) proof = await this.createProof('pair', confirmedWifiHost)
    if (epoch !== this.epoch) throw new HostError('STALE_CONNECTION')
    const response = await this.fetch(
      '/pair',
      {
        method: 'POST',
        data: {
          code: String(code).trim(),
          deviceName: String(deviceName || '大狗移动端').slice(0, 80),
          ...(proof ? { proof } : {}),
        },
      },
      false,
    )
    if (epoch !== this.epoch) throw new HostError('STALE_CONNECTION')
    const expiresAt =
      typeof response.expiresAt === 'number' ? response.expiresAt : Date.parse(response.expiresAt)
    if (
      typeof response.token !== 'string' ||
      response.token.length < 16 ||
      /[\r\n]/.test(response.token) ||
      typeof response.deviceId !== 'string' ||
      !Number.isFinite(expiresAt) ||
      expiresAt <= Date.now()
    )
      throw new HostError('PAIRING_FAILED')
    if (confirmedWifiHost && response.hostId !== confirmedWifiHost)
      throw new HostError('HOST_IDENTITY_CHANGED')
    this.token = response.token
    this.deviceId = response.deviceId
    this.expiresAt = expiresAt
    this.hostId = response.hostId || this.base
    if (this.durable && response.hostId)
      this.durable.remember(
        this.base,
        { hostId: response.hostId, deviceId: this.deviceId },
        confirmedWifiHost,
      )
    return { deviceId: this.deviceId, expiresAt }
  }
  async createProof(purpose, confirmedWifiHost) {
    const epoch = this.epoch
    const identity = await this.identity()
    if (epoch !== this.epoch) throw new HostError('STALE_CONNECTION')
    const challenge = await this.fetch(
      '/challenge',
      { method: 'POST', data: { publicKey: identity.publicKey, purpose } },
      false,
    )
    const pinned = this.durable?.host(this.base)
    // A private address can be reassigned. Only an explicitly confirmed new
    // LAN QR pins a replacement host; resume always requires the previous pin.
    const expected = purpose === 'pair' && confirmedWifiHost ? confirmedWifiHost : pinned?.hostId
    if (expected && expected !== challenge.hostId) throw new HostError('HOST_IDENTITY_CHANGED')
    if (
      typeof challenge.payload !== 'string' ||
      challenge.payload.length > 2048 ||
      challenge.expiresAt <= Date.now()
    )
      throw new HostError('CHALLENGE_EXPIRED')
    const fields = challenge.payload.split('\n')
    if (
      fields.length !== 6 ||
      fields[0] !== 'bigdog.mobile.auth.v1' ||
      fields[1] !== challenge.hostId ||
      fields[3] !== purpose ||
      fields[4] !== challenge.challengeId ||
      Number(fields[5]) !== challenge.expiresAt
    )
      throw new HostError('INVALID_DEVICE_PROOF')
    return {
      publicKey: identity.publicKey,
      challengeId: challenge.challengeId,
      signature: await identity.sign(challenge.payload),
      encoding: identity.encoding,
    }
  }
  async resume(address) {
    this.disconnect()
    this.base = normalizeHost(address)
    const epoch = this.epoch,
      proof = await this.createProof('resume')
    if (epoch !== this.epoch) throw new HostError('STALE_CONNECTION')
    const response = await this.fetch('/resume', { method: 'POST', data: { proof } }, false)
    if (epoch !== this.epoch) throw new HostError('STALE_CONNECTION')
    if (
      typeof response.token !== 'string' ||
      response.expiresAt <= Date.now() ||
      !response.hostId ||
      !response.deviceId
    )
      throw new HostError('PAIRING_FAILED')
    this.durable?.remember(this.base, { hostId: response.hostId, deviceId: response.deviceId })
    this.token = response.token
    this.expiresAt = response.expiresAt
    this.deviceId = response.deviceId
    this.hostId = response.hostId
  }
  authorization() {
    if (!this.token || this.expiresAt <= Date.now()) throw new HostError('NOT_CONNECTED')
    return { Authorization: `Bearer ${this.token}` }
  }
  async fetch(path, options = {}, authorized = true) {
    const epoch = this.epoch
    let response
    try {
      response = await this.request({
        url: `${this.base}/mobile/v1${path}`,
        timeout: 12000,
        ...options,
        header: { 'Content-Type': 'application/json', ...(authorized ? this.authorization() : {}) },
      })
    } catch (error) {
      if (error instanceof HostError) throw error
      const code = String(error?.code || error?.message || '')
      if (
        /^(HOST_IDENTITY_CHANGED|DEVICE_REVOKED|AUTH_INVALID|AUTH_REQUIRED|PAIRING_FAILED|CERTIFICATE_MISMATCH|TLS_PIN_MISMATCH|STALE_CONNECTION)$/.test(
          code,
        )
      )
        throw new HostError(code)
      throw new HostError('NETWORK_ERROR')
    }
    if (epoch !== this.epoch) throw new HostError('STALE_CONNECTION')
    if (response.statusCode < 200 || response.statusCode >= 300) {
      throw new HostError(
        response.data?.error?.code ||
          (response.statusCode === 401
            ? 'UNAUTHORIZED'
            : response.statusCode === 429
              ? 'RATE_LIMITED'
              : 'NETWORK_ERROR'),
      )
    }
    return response.data
  }
  async rpc(method, params = {}) {
    if (this.identity && this.expiresAt && this.expiresAt <= Date.now() + 30000) await this.renew()
    const id = newRequestId()
    const options = {
      method: 'POST',
      timeout: method === 'artifacts.preview' ? 180000 : method === 'capabilities' ? 8000 : 12000,
      data: { version: 1, id, method, params },
    }
    let reply
    try {
      reply = await this.fetch('/rpc', options)
    } catch (error) {
      if (!this.identity || error?.code !== 'UNAUTHORIZED') throw error
      await this.renew()
      reply = await this.fetch('/rpc', options)
    }
    if (!reply || reply.version !== 1 || reply.id !== id || typeof reply.ok !== 'boolean')
      throw new HostError('INVALID_RESPONSE')
    if (!reply.ok) throw new HostError(reply.error?.code || 'COMMAND_REJECTED')
    return reply.value
  }
  async renew() {
    if (this.renewing) return this.renewing
    this.renewing = this.resume(this.base).finally(() => {
      this.renewing = undefined
    })
    return this.renewing
  }
  artifactUrl(sessionId, artifactId) {
    if (!/^[0-9a-f-]{20,64}$/i.test(sessionId) || !/^[a-f0-9]{64}$/i.test(artifactId))
      throw new HostError('INVALID_ARTIFACT')
    return `${this.base}/mobile/v1/artifacts/${encodeURIComponent(sessionId)}/${encodeURIComponent(artifactId)}`
  }
  async readArtifact(sessionId, artifact, progress, { sink, current = () => true } = {}) {
    if (artifact.bytes > 24 * 1024 * 1024) throw new HostError('FILE_TOO_LARGE')
    if (!Number.isSafeInteger(artifact.bytes) || artifact.bytes < 0)
      throw new HostError('INVALID_ARTIFACT')
    const bytes = sink ? null : new Uint8Array(artifact.bytes)
    const initialEpoch = this.epoch
    const valid = () => current() && this.epoch === initialEpoch
    if (!valid()) throw new HostError('STALE_CONNECTION')
    let offset = sink ? sink.start() : 0
    if (!Number.isSafeInteger(offset) || offset < 0 || offset > artifact.bytes)
      throw new HostError('SAVE_FAILED')
    while (offset < artifact.bytes) {
      if (!valid()) throw new HostError('STALE_CONNECTION')
      const request = { sessionId, artifactId: artifact.id, offset }
      const epoch = this.epoch
      let part
      try {
        part = await this.rpc('artifacts.read', request)
      } catch (e) {
        if (epoch !== this.epoch || !valid() || e.code !== 'NETWORK_ERROR') throw e
        part = await this.rpc('artifacts.read', request)
      }
      if (
        part.digest !== artifact.digest ||
        part.bytes !== artifact.bytes ||
        !Number.isSafeInteger(part.nextOffset) ||
        part.nextOffset <= offset ||
        part.nextOffset > artifact.bytes
      )
        throw new HostError('INVALID_ARTIFACT')
      if (!valid()) throw new HostError('STALE_CONNECTION')
      if (typeof part.base64 !== 'string' || part.base64.length > 256 * 1024)
        throw new HostError('INVALID_ARTIFACT')
      if (sink) {
        if (!sink.append(offset, part.base64)) throw new HostError('SAVE_FAILED')
      } else {
        const decoded = Uint8Array.from(atob(part.base64), (c) => c.charCodeAt(0))
        if (decoded.length !== part.nextOffset - offset) throw new HostError('INVALID_ARTIFACT')
        bytes.set(decoded, offset)
      }
      offset = part.nextOffset
      progress?.(Math.round((offset * 100) / artifact.bytes))
    }
    if (!valid()) throw new HostError('STALE_CONNECTION')
    if (sink) return
    if (globalThis.crypto?.subtle) {
      const hash = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))
      let hex = ''
      for (const value of hash) hex += value.toString(16).padStart(2, '0')
      if (hex !== artifact.digest) throw new HostError('INVALID_ARTIFACT')
    }
    return bytes
  }
}

export function uniRequest(options) {
  if (options.lanCertificate && !globalThis.BigDogNative?.network)
    throw new HostError('NATIVE_REQUIRED')
  if (globalThis.BigDogNative?.network)
    return fetch(options.url, {
      method: options.method,
      timeout: options.timeout,
      headers: options.header,
      ...(options.lanCertificate ? { lanCertificate: options.lanCertificate } : {}),
      ...(options.data === undefined ? {} : { body: JSON.stringify(options.data) }),
    }).then(async (response) => ({
      statusCode: response.status,
      data: options.dataType === 'text' ? await response.text() : await response.json(),
    }))
  return new Promise((resolve, reject) =>
    uni.request({ ...options, success: resolve, fail: reject }),
  )
}

/* global uni */
/** One synchronous durable write precedes any command transmission. Storage failure stops the send. */
export class DurableState {
  constructor(storage, key = 'bigdog.mobile.state.v2') {
    this.storage = storage
    this.key = key
    const raw = storage.get(key)
    this.value = raw
      ? JSON.parse(raw)
      : { version: 2, hosts: {}, drafts: {}, pending: {}, notices: {} }
    if (this.value.version !== 2 || !this.value.hosts || !this.value.pending || !this.value.drafts)
      throw new Error('LOCAL_STATE_INVALID')
    this.value.queue ??= Object.fromEntries(
      Object.entries(this.value.pending).map(([key, command]) => [
        command.requestId,
        { key, ...command },
      ]),
    )
    this.cacheKey = key + '.views'
    this.lastSaved = raw
    let cached = {}
    try {
      const source = storage.get(this.cacheKey)
      if (source) {
        const parsed = JSON.parse(source)
        if (parsed?.version === 1) {
          cached = parsed
          this.lastCache = source
        }
      }
    } catch {
      // A damaged, disposable read cache must never discard unsent requests.
    }
    this.value.catalogs ??= cached.catalogs ?? {}
    this.value.history ??= cached.history ?? {}
    this.value.botViews ??= cached.botViews ?? {}
    // Legacy v2 kept these fields inline. Migrate them before the first ledger write.
    this.cacheDirty = Boolean(
      raw &&
      !this.lastCache &&
      [this.value.history, this.value.catalogs, this.value.botViews].some(
        (v) => Object.keys(v).length,
      ),
    )
    this.value.receipts ??= {}
    const connection = this.value.connection
    for (const command of Object.values(this.value.queue)) {
      if (
        command.envelope &&
        !command.serverOrigin &&
        connection?.remoteMode &&
        connection.chosenRemote === command.envelope.target &&
        connection.serverAddress
      ) {
        try {
          const target = new URL(connection.serverAddress)
          command.serverOrigin =
            target.origin +
            (/^\/relay\/[A-Za-z0-9_-]{43}$/.test(target.pathname) ? target.pathname : '')
        } catch {}
      }
    }
  }
  // Write the latest bounded snapshot independently from the acknowledgement ledger.
  // A full or locked cache must not block a command, approval or receipt.
  rememberView(section, key, value) {
    const bucket = this.value[section]
    const encoded = JSON.stringify(value)
    if (JSON.stringify(bucket[key]) === encoded) return false
    delete bucket[key]
    bucket[key] = JSON.parse(encoded)
    this.cacheDirty = true
    this.saveViews()
    return true
  }
  saveViews() {
    const { history, catalogs, botViews } = this.value
    const views = { version: 1, history, catalogs, botViews }
    try {
      let encoded = JSON.stringify(views)
      for (const bucket of [botViews, history, catalogs]) {
        for (const key of Object.keys(bucket)) {
          if (encoded.length < 3 * 1024 * 1024) break
          delete bucket[key]
          encoded = JSON.stringify(views)
        }
      }
      if (encoded !== this.lastCache) this.storage.set(this.cacheKey, encoded)
      this.lastCache = encoded
      this.cacheDirty = false
    } catch {
      this.cacheDirty = true
    }
  }
  save() {
    if (this.cacheDirty) this.saveViews()
    // Drafts and the request queue stay in a single atomic update across sends.
    const { history, catalogs, botViews, ...ledger } = this.value
    const encoded = JSON.stringify(ledger)
    if (encoded === this.lastSaved) return
    this.storage.set(this.key, encoded)
    this.lastSaved = encoded
  }
  host(address) {
    return this.value.hosts[address]
  }
  remember(address, identity, confirmedWifiHost) {
    const existing = this.host(address)
    if (
      existing &&
      existing.hostId !== identity.hostId &&
      (confirmedWifiHost !== identity.hostId || !/^https:\/\/[\d.]+:48219$/.test(address))
    )
      throw new Error('HOST_IDENTITY_CHANGED')
    this.value.hosts[address] = identity
    this.save()
  }
  list() {
    return Object.values(this.value.queue)
  }
}
export function mobileStorage() {
  if (globalThis.BigDogNative)
    return {
      get: (key) => globalThis.BigDogNative.secureGet(key),
      set: (key, value) => {
        if (!globalThis.BigDogNative.secureSet(key, value)) throw new Error('VAULT_WRITE_FAILED')
      },
    }
  return {
    get: (key) => uni.getStorageSync(key) || '',
    set: (key, value) => uni.setStorageSync(key, value),
  }
}

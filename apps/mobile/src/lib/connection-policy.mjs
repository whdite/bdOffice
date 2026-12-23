const routes = {
  lan: '局域网直连',
  p2p: '点对点直连',
  turn: 'TURN 中继',
  relay: '加密中继',
  disconnected: '重新连接中',
}
export function routeName(mode) {
  return routes[String(mode || '').toLowerCase()] || '加密连接'
}
export function isLoopback(url) {
  try {
    return ['localhost', '127.0.0.1', '10.0.2.2'].includes(new URL(url).hostname)
  } catch {
    return false
  }
}
export function connectionFailure(error) {
  const code = String(error?.code || error?.message || '')
  if (
    /AUTH|REVOKED|IDENTITY|SIGNATURE|PROOF|INVALID_|FORBIDDEN|PAIRING|DENIED|KEY_MISMATCH|STALE_CONNECTION/i.test(
      code,
    )
  )
    return false
  return /TIMEOUT|timed out|unavailable|webrtc|ice failed|socket|transport|handshake|offline|network|fetch|closed|disconnected|connect failed/i.test(
    code,
  )
}
// One extra attempt through the same authenticated server if the direct channel
// failed during setup. No network retry is allowed to bypass identity checks.
export async function connectWithRoute(connect, server, id, relay) {
  try {
    return await connect(server, id, relay)
  } catch (error) {
    if (relay || !connectionFailure(error)) throw error
    return connect(server, id, true)
  }
}

export function authorizationFailure(reason) {
  return /AUTH|REVOKED|IDENTITY|SIGNATURE|PROOF|FORBIDDEN|PAIRING|DENIED|KEY_MISMATCH|CERTIFICATE|TLS_PIN|TOKEN_EXPIRED/i.test(
    String(reason?.code || reason?.message || ''),
  )
}

// Coalesce foreground, Wi-Fi and socket notifications. A busy transfer leaves
// the kick pending until the caller can switch channels without losing a send.
export class LinkRecovery {
  constructor() {
    this.reset()
  }
  reset() {
    this.blocked = false
    this.failures = 0
    this.due = Infinity
  }
  kick(now, manual = false) {
    if (manual) this.reset()
    if (!this.blocked) this.due = Math.min(now, this.due)
  }
  dueNow(now, busy) {
    if (busy || this.blocked || now < this.due) return false
    this.due = Infinity
    return true
  }
  failed(reason, now) {
    if (
      authorizationFailure(reason) ||
      (!connectionFailure(reason) &&
        !['NOT_CONNECTED', 'HOST_OFFLINE', 'RATE_LIMITED'].includes(
          reason?.code || reason?.message,
        ))
    ) {
      this.blocked = true
      this.due = Infinity
      return
    }
    const delay = [2000, 5000, 10000, 20000, 45000][Math.min(4, this.failures++)]
    this.due = now + (reason?.code === 'RATE_LIMITED' ? Math.max(delay, 30000) : delay)
  }
}

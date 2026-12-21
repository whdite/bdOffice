/** Self-contained invitation. Never include account passwords or durable device credentials. */
export interface PairingInvitation {
  v: 1
  server: string
  host: string
  name: string
  key: string
  code: string
  ticket: string
  expires: number
}
export function isManagedServer(value: string) {
  try {
    const url = new URL(value)
    const host =
      url.origin === 'https://cloud.deepthink-lab.com' ||
      ['127.0.0.1', 'localhost', '10.0.2.2'].includes(url.hostname)
    return (
      host &&
      !url.username &&
      !url.password &&
      !url.hash &&
      !url.search &&
      /^\/relay\/[A-Za-z0-9_-]{43}$/.test(url.pathname)
    )
  } catch {
    return false
  }
}
export function pairingServer(value: string): string {
  const url = new URL(value)
  if (
    url.username ||
    url.password ||
    url.search ||
    url.hash ||
    (url.pathname !== '/' && !isManagedServer(value)) ||
    (url.protocol !== 'https:' &&
      !(url.protocol === 'http:' && ['localhost', '127.0.0.1', '10.0.2.2'].includes(url.hostname)))
  )
    throw new Error('INVALID_SERVER')
  return url.origin + (url.pathname === '/' ? '' : url.pathname)
}
function validate(value: unknown, now: number): PairingInvitation {
  const v = value as PairingInvitation
  if (
    !v ||
    v.v !== 1 ||
    typeof v.server !== 'string' ||
    v.server.length > 256 ||
    typeof v.host !== 'string' ||
    !/^[a-zA-Z0-9_-]{1,128}$/.test(v.host) ||
    typeof v.name !== 'string' ||
    !v.name.trim() ||
    v.name.length > 80 ||
    typeof v.key !== 'string' ||
    !/^[A-Za-z0-9_-]{43}$/.test(v.key) ||
    typeof v.code !== 'string' ||
    !/^[a-f0-9]{12}$/.test(v.code) ||
    typeof v.ticket !== 'string' ||
    !/^[A-Za-z0-9_-]{43}$/.test(v.ticket) ||
    !Number.isSafeInteger(v.expires) ||
    v.expires > now + 10 * 60_000
  )
    throw new Error('INVALID_PAIRING_INVITATION')
  if (v.expires <= now) throw new Error('PAIRING_EXPIRED')
  return {
    v: 1,
    server: pairingServer(v.server),
    host: v.host,
    name: v.name.trim(),
    key: v.key,
    code: v.code,
    ticket: v.ticket,
    expires: v.expires,
  }
}
export function encodePairingInvitation(value: PairingInvitation, now = Date.now()): string {
  const bytes = new TextEncoder().encode(JSON.stringify(validate(value, now)))
  return (
    'bigdog-pair:v1:' +
    btoa(String.fromCharCode(...bytes))
      .replace(/\+/g, '-')
      .replace(/\//g, '_')
      .replace(/=+$/, '')
  )
}
export function parsePairingInvitation(text: string, now = Date.now()): PairingInvitation {
  const source = text.trim()
  if (source.length > 2048 || !/^bigdog-pair:v1:[A-Za-z0-9_-]+$/.test(source))
    throw new Error('INVALID_PAIRING_INVITATION')
  let value: unknown
  try {
    const encoded = source.slice('bigdog-pair:v1:'.length).replace(/-/g, '+').replace(/_/g, '/')
    value = JSON.parse(
      new TextDecoder('utf-8', { fatal: true }).decode(
        Uint8Array.from(atob(encoded), (c) => c.charCodeAt(0)),
      ),
    )
  } catch {
    throw new Error('INVALID_PAIRING_INVITATION')
  }
  return validate(value, now)
}
export function pairingProofPayload(
  origin: string,
  ticket: string,
  device: { deviceId: string; identityKey: string; name: string },
) {
  return (
    'bigdog.mobile.auth.v1\n' +
    JSON.stringify([
      'remote-pair-v1',
      origin,
      ticket,
      device.deviceId,
      device.identityKey,
      device.name,
    ])
  )
}

// Wi-Fi invitations do not contain cloud credentials and are never sent to a relay.
export function isPrivateIPv4(ip: string) {
  const parts = ip.split('.')
  if (parts.length !== 4 || !parts.every((x) => /^(0|[1-9]\d{0,2})$/.test(x) && Number(x) <= 255))
    return false
  const [a, b] = parts.map(Number)
  return a === 10 || (a === 172 && b! >= 16 && b! <= 31) || (a === 192 && b === 168)
}
export interface WifiInvitation {
  v: 1
  server: string
  host: string
  name: string
  code: string
  expires: number
  certificate: string
}
function validateWifi(v: WifiInvitation, now: number): WifiInvitation {
  if (
    !v ||
    v.v !== 1 ||
    typeof v.server !== 'string' ||
    !/^https:\/\/[0-9.]+:48219$/.test(v.server) ||
    !isPrivateIPv4(new URL(v.server).hostname) ||
    typeof v.name !== 'string' ||
    !v.name.trim() ||
    v.name.length > 80 ||
    typeof v.host !== 'string' ||
    !/^[A-Za-z0-9_-]{1,128}$/.test(v.host) ||
    typeof v.code !== 'string' ||
    !/^[0-9a-f]{12}$/.test(v.code) ||
    !Number.isSafeInteger(v.expires) ||
    v.expires > now + 600000 ||
    typeof v.certificate !== 'string' ||
    !/^[A-Za-z0-9+/]{256,1600}={0,2}$/.test(v.certificate)
  )
    throw Error('INVALID_PAIRING_INVITATION')
  if (v.expires <= now) throw Error('PAIRING_EXPIRED')
  return {
    v: 1,
    server: v.server,
    host: v.host,
    name: v.name.trim(),
    code: v.code,
    expires: v.expires,
    certificate: v.certificate,
  }
}
export function encodeWifiInvitation(input: WifiInvitation, now = Date.now()) {
  const { certificate, ...fields } = validateWifi(input, now)
  const text =
    'bigdog-lan:v1:' +
    btoa(String.fromCharCode(...new TextEncoder().encode(JSON.stringify(fields)))) +
    '.' +
    certificate
  if (text.length > 2048) throw Error('INVALID_PAIRING_INVITATION')
  return text
}
export function parseMobileInvitation(
  value: string,
  now = Date.now(),
): PairingInvitation | WifiInvitation {
  const text = value.trim()
  if (!text.startsWith('bigdog-lan:v1:')) return parsePairingInvitation(text, now)
  if (text.length > 2048) throw Error('INVALID_PAIRING_INVITATION')
  const parts = text.slice('bigdog-lan:v1:'.length).split('.')
  if (parts.length !== 2) throw Error('INVALID_PAIRING_INVITATION')
  let fields
  try {
    fields = JSON.parse(
      new TextDecoder('utf-8', { fatal: true }).decode(
        Uint8Array.from(atob(parts[0]!), (c) => c.charCodeAt(0)),
      ),
    )
  } catch {
    throw Error('INVALID_PAIRING_INVITATION')
  }
  return validateWifi({ ...fields, certificate: parts[1] }, now)
}

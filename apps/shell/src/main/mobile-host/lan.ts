import { networkInterfaces } from 'node:os'
import { BlockList, isIPv4 } from 'node:net'
import { randomBytes, X509Certificate, createPrivateKey } from 'node:crypto'
import 'reflect-metadata'
import {
  X509CertificateGenerator,
  BasicConstraintsExtension,
  SubjectAlternativeNameExtension,
  KeyUsagesExtension,
  KeyUsageFlags,
  ExtendedKeyUsageExtension,
  ExtendedKeyUsage,
} from '@peculiar/x509'
import type { SecureSettings } from '@bigdogoffice/remote-core/host'
import { isPrivateIPv4 } from '@bigdogoffice/remote-core/pairing'

export function lanInterfaces(interfaces = networkInterfaces()) {
  return Object.entries(interfaces)
    .flatMap(([name, addresses]) =>
      (addresses || []).flatMap((a) => {
        if (
          a.internal ||
          a.family !== 'IPv4' ||
          !isIPv4(a.address) ||
          !isPrivateIPv4(a.address) ||
          !a.cidr
        )
          return []
        const prefix = Number(a.cidr.split('/')[1])
        if (!Number.isInteger(prefix) || prefix < 8 || prefix > 30) return []
        const score =
          /virtual|vmware|vbox|vethernet|docker|vpn|tunnel|tailscale|^utun|wsl|tun\d/i.test(name)
            ? 0
            : /wi-?fi|wlan|无线|^wl/i.test(name)
              ? 2
              : 1
        return [{ address: a.address, prefix, score }]
      }),
    )
    .sort((a, b) => b.score - a.score)
}
export type LanBinding = { address: string; prefix: number; key: string; cert: string; der: string }
export function localPeers(binding: Pick<LanBinding, 'address' | 'prefix'>) {
  const network = new BlockList()
  network.addSubnet(binding.address, binding.prefix, 'ipv4')
  return (peer: string | undefined) => !!peer && isPrivateIPv4(peer) && network.check(peer, 'ipv4')
}

async function issue(address: string) {
  // A compact standard EC certificate keeps the invitation readable on small displays.
  const crypto = globalThis.crypto
  const keys = await crypto.subtle.generateKey({ name: 'ECDSA', namedCurve: 'P-256' }, true, [
    'sign',
    'verify',
  ])
  const cert = await X509CertificateGenerator.createSelfSigned(
    {
      serialNumber: '01' + randomBytes(15).toString('hex'),
      name: 'CN=BigDog LAN',
      keys,
      signingAlgorithm: { name: 'ECDSA', hash: 'SHA-256' },
      notBefore: new Date(Date.now() - 86400000),
      notAfter: new Date(Date.now() + 365 * 86400000),
      extensions: [
        new BasicConstraintsExtension(false),
        new SubjectAlternativeNameExtension([{ type: 'ip', value: address }]),
        new KeyUsagesExtension(KeyUsageFlags.digitalSignature, true),
        new ExtendedKeyUsageExtension([ExtendedKeyUsage.serverAuth], false),
      ],
    },
    crypto,
  )
  const der = Buffer.from(await crypto.subtle.exportKey('pkcs8', keys.privateKey))
  const key = createPrivateKey({ key: der, type: 'pkcs8', format: 'der' })
    .export({ type: 'pkcs8', format: 'pem' })
    .toString()
  return { cert: cert.toString('pem'), key }
}

// Persist the key only via the OS protected vault. The QR carries the public
// certificate for this IP, not a root CA or any private material.
export async function lanBinding(vault: SecureSettings, preferred?: string): Promise<LanBinding> {
  const all = lanInterfaces()
  const endpoint = preferred ? all.find((a) => a.address === preferred) : all[0]
  if (!endpoint)
    throw Object.assign(Error('No private address'), { code: 'REMOTE_WIFI_UNAVAILABLE' })
  const { address, prefix } = endpoint
  const slot = 'lan-tls-v1:' + address
  const raw = await vault.get(slot)
  let pair = raw ? (JSON.parse(raw) as { key: string; cert: string }) : undefined
  if (pair) {
    const info = new X509Certificate(pair.cert)
    if (!info.checkIP(address) || Date.parse(info.validTo) < Date.now() + 86400000) pair = undefined
  }
  if (!pair) {
    pair = await issue(address)
    await vault.set(slot, JSON.stringify(pair))
  }
  return { address, prefix, ...pair, der: new X509Certificate(pair.cert).raw.toString('base64') }
}

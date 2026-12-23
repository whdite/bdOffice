/** Verify what will be installed, including the WebView entry, bridge and app-owned classes. */
import { readFile, readdir } from 'node:fs/promises'
import { resolve, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import assert from 'node:assert/strict'
import JSZip from 'jszip'

const root = fileURLToPath(new URL('../', import.meta.url))

// Read class definitions rather than counting strings referenced by other classes.
function definedClasses(dex) {
  assert.equal(dex.toString('ascii', 0, 4), 'dex\n')
  const offset = (at) => dex.readUInt32LE(at)
  const strings = offset(60),
    types = offset(68),
    count = offset(96),
    start = offset(100)
  assert(start + count * 32 <= dex.length)
  const names = []
  for (let i = 0; i < count; i++) {
    const type = offset(start + 32 * i)
    const descriptor = offset(types + 4 * type)
    let p = offset(strings + 4 * descriptor)
    while (dex[p++] & 128) {}
    const end = dex.indexOf(0, p)
    assert(end >= p)
    names.push(dex.toString('utf8', p, end))
  }
  return names
}

export async function verifyAndroid(apk, webRoot = join(root, 'apps/mobile/dist/build/h5')) {
  const zip = await JSZip.loadAsync(await readFile(apk))
  async function bytes(rel) {
    const item = zip.file('assets/www/' + rel)
    assert(item, 'Android asset missing: ' + rel)
    return item.async('nodebuffer')
  }
  async function verifyDir(prefix = '') {
    for (const e of await readdir(join(webRoot, prefix), { withFileTypes: true })) {
      const name = prefix + e.name
      if (e.isDirectory()) await verifyDir(name + '/')
      else if (e.isFile() && name !== 'static/THIRD-PARTY-NOTICES.txt') {
        assert(
          (await bytes(name)).equals(await readFile(join(webRoot, name))),
          'Stale asset: ' + name,
        )
      }
    }
  }
  await verifyDir()
  const html = (await bytes('index.html')).toString('utf8')
  const refs = [...html.matchAll(/(?:src|href)="\/?(assets\/[^"?#]+)"/g)]
  assert(
    refs.some((r) => r[1].endsWith('.js')),
    'No mobile entry script',
  )
  for (const [, name] of refs) await bytes(name)
  assert((await bytes('static/THIRD-PARTY-NOTICES.txt')).length > 0)
  const classes = new Set()
  for (const f of zip.file(/^classes\d*\.dex$/)) {
    for (const n of definedClasses(await f.async('nodebuffer'))) classes.add(n)
  }
  for (const name of [
    'MainActivity',
    'MainActivity$Bridge',
    'NativeNetwork',
    'NativeQr',
    'NativeRtc',
    'MobileDownload',
    'BigDogPushService',
  ]) {
    assert(classes.has('Loffice/bigdog/mobile/' + name + ';'), 'Missing Android class: ' + name)
  }
  return { webEntry: true, resources: true, nativeClasses: true }
}
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  assert(process.argv[2], 'Pass the assembled APK file')
  console.log(JSON.stringify(await verifyAndroid(resolve(process.argv[2]))))
}

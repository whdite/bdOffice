/**
 * Guards the approved BigDog artwork from accidental upstream asset merges.
 * Run from either source tree:
 *   node tools/test-brand-assets.mjs
 * Optional Windows candidate checks:
 *   node tools/test-brand-assets.mjs --unpacked <dir> --installer <setup.exe>
 */
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { existsSync, readFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'
import { execFileSync } from 'node:child_process'
const repo = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(join(repo, 'package.json'))
const file = (path) => readFileSync(join(repo, path))
const sha = (bytes) => createHash('sha256').update(bytes).digest('hex')
const approved = {
  app: 'd3c3fa2bda182297313575b0d8ae6ad4ab55cf193efcdd7e8adbc6704dce4d5b',
  ico: '2a1b1a7d635f4e30109104a3983b5c8f3db03570a18732aed40baf9cd1f5baf9',
  icns: 'e9cf46c071563383bfc4b9c2b470ca3f4eefd5e273962069e7a30fdf657fd446',
  appSvgImage: '11f4dcd14558e8a44d24afeb9a929db0d08dcdaef651c741308ee21193736c57',
  aiSvgImage: '9695ef0a1b198c194195b210a19c705968b95a180609fdce1d248a20d2e9749b',
  mobile: '07e6c2565eff5b9e41a28b8f034d213af6e6bfad5ccae8cab7efbe648c43c67c',
}
const linux = {
  16: '4d03d4d8dc77308ac3a7d6240c7e6f2905f5ebfb14b4466523e9644bc6a95e1a',
  32: 'be60d8598645468cfc0007a5142f69359847da0bf3d0f4a8e5d8b62acbccf661',
  48: '9dc6522cc505e3f181ae0b424de5a8d46120af843e98e9328f40c65fa22cfdcb',
  64: 'd898a469c064c12859cef0ae10beded6d1eace99a7611361e2cc7737bd25ab78',
  128: 'd8ccf007ead4e0b563180da20d51a617d2c50974d58ac51ba5ada0c56f0c3cfd',
  256: 'f913cf53990164d6dc98594f4f3f11f2cef2ea9356844080d3a2fcd2784ff207',
  512: '2579b6a9978641f8417c0dc4f708bbfa89dc78498ee613dc2456a7a0fcf06613',
  1024: approved.app,
}
let count = 0
function check(path, hash) {
  assert.equal(sha(file(path)), hash, 'Unexpected product artwork: ' + path)
  count++
}
function checkSvg(path, hash) {
  const embedded = [
    ...file(path)
      .toString('utf8')
      .matchAll(/data:image\/png;base64,([A-Za-z0-9+/=]+)/g),
  ]
  assert.equal(embedded.length, 1, 'Expected one approved embedded image: ' + path)
  assert.equal(
    sha(Buffer.from(embedded[0][1], 'base64')),
    hash,
    'Unexpected product artwork: ' + path,
  )
  count++
}
for (const app of ['shell', 'docs']) {
  check('apps/' + app + '/build/icon.png', approved.app)
  check('apps/' + app + '/build/icon-mac.png', approved.app)
  check('apps/' + app + '/build/icon.ico', approved.ico)
  check('apps/' + app + '/build/icon.icns', approved.icns)
}
for (const [size, hash] of Object.entries(linux))
  check('apps/shell/build/icons/' + size + 'x' + size + '.png', hash)
for (const app of ['docs', 'sheets', 'slides'])
  check('apps/' + app + '/src/renderer/assets/app-icon.png', approved.app)
check('apps/shell/src/renderer/src/assets/app-icon.png', approved.app)
checkSvg('apps/shell/build/icon.svg', approved.appSvgImage)
checkSvg('apps/shell/src/renderer/src/assets/app-icon.svg', approved.appSvgImage)
checkSvg('apps/shell/src/renderer/src/assets/chat-icon.svg', approved.aiSvgImage)
for (const app of ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html'])
  checkSvg('apps/' + app + '/src/renderer/assets/ai-icon.svg', approved.aiSvgImage)
check('apps/mobile/android/app/src/main/res/drawable/dog.png', approved.mobile)
const chatPng = 'apps/shell/src/renderer/src/assets/chat-icon.png'
if (existsSync(join(repo, chatPng))) check(chatPng, approved.aiSvgImage)
console.log('PASS: ' + count + ' source product assets match the visually audited BigDog artwork.')

const config = require(join(repo, 'apps/shell/electron-builder.cjs'))
assert.equal(config.appId, 'com.deepthinkx.bigdogoffice')
assert.equal(config.extraMetadata.name, 'bigdogoffice')
assert.equal(config.extraMetadata.desktopName, 'bigdogoffice.desktop')
assert.equal(config.win.executableName, 'bigdogoffice')
assert.equal(config.linux.executableName, 'bigdogoffice')
assert.equal(config.nsis.installerIcon, 'build/icon.ico')
assert.equal(config.nsis.uninstallerIcon, 'build/icon.ico')
assert.equal(
  config.fileAssociations,
  undefined,
  'Windows associations must use the ownership-aware installer',
)
assert.equal(config.win.fileAssociations, undefined)
const namespace = Buffer.from('50e065bc313411e69bab38c9862bdaf3', 'hex')
function uuid5(name) {
  const b = createHash('sha1').update(namespace).update(name).digest().subarray(0, 16)
  b[6] = (b[6] & 15) | 80
  b[8] = (b[8] & 63) | 128
  const h = b.toString('hex')
  return [h.slice(0, 8), h.slice(8, 12), h.slice(12, 16), h.slice(16, 20), h.slice(20)].join('-')
}
assert.equal(uuid5('com.genoffice.app'), '1ece084f-9421-5efe-a4ac-d7f537691850')
assert.equal(uuid5(config.appId), '3f5d7f63-7594-530f-aed1-e642bab389d9')
console.log('PASS: new application/installer identity differs from the upstream GUID.')

function arg(name) {
  const i = process.argv.indexOf(name)
  return i < 0 ? undefined : resolve(process.argv[i + 1])
}
const unpacked = arg('--unpacked')
const installer = arg('--installer')
const ico = file('apps/shell/build/icon.ico')
async function checkExeIcon(exe) {
  const { createCanvas, loadImage } = require('@napi-rs/canvas')
  const command =
    "$ProgressPreference='SilentlyContinue'; Add-Type -AssemblyName System.Drawing; " +
    "$i=[Drawing.Icon]::ExtractAssociatedIcon('" +
    exe.replaceAll("'", "''") +
    "'); " +
    '$b=$i.ToBitmap(); $m=[IO.MemoryStream]::new(); ' +
    '$b.Save($m,[Drawing.Imaging.ImageFormat]::Png); ' +
    '[Convert]::ToBase64String($m.ToArray()); $m.Dispose(); $b.Dispose(); $i.Dispose()'
  const png = Buffer.from(
    execFileSync(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-EncodedCommand',
        Buffer.from(command, 'utf16le').toString('base64'),
      ],
      { encoding: 'utf8', windowsHide: true },
    ).trim(),
    'base64',
  )
  const actual = await loadImage(png)
  let expectedPng
  for (let i = 0; i < ico.readUInt16LE(4); i++) {
    const p = 6 + 16 * i
    if ((ico[p] || 256) === actual.width && (ico[p + 1] || 256) === actual.height) {
      const offset = ico.readUInt32LE(p + 12)
      expectedPng = ico.subarray(offset, offset + ico.readUInt32LE(p + 8))
      break
    }
  }
  assert(expectedPng, 'No matching approved ICO frame for Windows system icon size')
  const expected = await loadImage(expectedPng)
  function pixels(img) {
    const c = createCanvas(img.width, img.height)
    const ctx = c.getContext('2d')
    ctx.drawImage(img, 0, 0)
    return Buffer.from(ctx.getImageData(0, 0, img.width, img.height).data)
  }
  assert(
    pixels(actual).equals(pixels(expected)),
    'EXE icon is not the approved BigDog ICO frame: ' + exe,
  )
  console.log('PASS: Windows extracted icon matches approved pixels: ' + exe)
}
if (unpacked) {
  const { extractFile } = require('@electron/asar')
  const pkg = JSON.parse(extractFile(join(unpacked, 'resources/app.asar'), 'package.json'))
  assert.equal(pkg.name, 'bigdogoffice')
  assert.equal(pkg.productName, '大狗Office')
  assert.equal(pkg.desktopName, 'bigdogoffice.desktop')
  for (const ext of ['docx', 'xlsx', 'pptx', 'pdf', 'md', 'txt', 'json', 'html'])
    assert.equal(
      sha(readFileSync(join(unpacked, 'resources/file-icons', ext + '.ico'))),
      sha(file('apps/shell/build/' + ext + '.ico')),
    )
  for (const rel of ['native/bigdogoffice-xlsx-sidecar.exe', 'ocr/bigdogoffice-win-ocr.exe'])
    assert(
      existsSync(join(unpacked, 'resources', rel)),
      'Missing independently named helper: ' + rel,
    )
  console.log('PASS: packaged app name, file type icons and independent helper resources.')
  if (process.platform === 'win32') await checkExeIcon(join(unpacked, 'bigdogoffice.exe'))
}
if (installer && process.platform === 'win32') await checkExeIcon(installer)

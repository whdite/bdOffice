/** Exercise the built Windows app using only an isolated profile and the
 * checked-in blank template. Never call the print driver or open user files.
 * npm run build:all && node tools/test-windows-word-basics.mjs
 */
import assert from 'node:assert/strict'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'
import { setTimeout as wait } from 'node:timers/promises'
import JSZip from 'jszip'

if (process.platform !== 'win32') {
  console.log('Skip Windows Word controls on this OS.')
  process.exit(0)
}
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const { _electron } = createRequire(import.meta.url)('playwright')
const cwd = join(root, 'apps/shell')
const dir = await mkdtemp(join(tmpdir(), 'bdo-word-controls-'))
const profile = join(dir, 'profile')
const sample = join(dir, 'paragraph.docx')
const bytes = await readFile(join(cwd, 'build/shell-new/blank.docx'))
const doc = await JSZip.loadAsync(bytes)
const xml = await doc.file('word/document.xml').async('string')
assert.match(xml, /<w:p\/>/)
const data = ['第一段 0123', '布局控制', '结束']
doc.file(
  'word/document.xml',
  xml.replace(
    '<w:p/>',
    data.map((text) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>').join(''),
  ),
)
await writeFile(sample, await doc.generateAsync({ type: 'nodebuffer' }))
const { ELECTRON_RUN_AS_NODE, NODE_OPTIONS, ...env } = process.env
let app
try {
  app = await _electron.launch({
    cwd,
    executablePath: join(root, 'node_modules/electron/dist/electron.exe'),
    args: [
      '--user-data-dir=' + profile,
      '--window-position=-6000,-6000',
      '--disable-background-networking',
      '--disable-background-timer-throttling',
      '--disable-renderer-backgrounding',
      cwd,
    ],
    env: {
      ...env,
      GENOFFICE_USER_DATA: profile,
      GENOFFICE_E2E: '1',
      GENOFFICE_LANG: 'zh',
      GENOFFICE_NO_SPARE_VIEW: '1',
      BIGDOG_OFFICIAL_TELEMETRY: '0',
    },
    timeout: 23000,
  })
  async function choose(expr) {
    for (let i = 0; i < 130; i++) {
      for (const page of app.context().pages())
        if (await page.evaluate(expr).catch(() => false)) return page
      await wait(100)
    }
    throw Error('Editor failed to become ready')
  }
  const home = await choose(() => !!window.aiOffice?.newDoc)
  await app.evaluate(({ dialog }) => {
    dialog.showSaveDialog = async () => ({ canceled: true })
    dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false })
  })
  await home.evaluate((f) => window.aiOffice.openPath(f), sample)
  const page = await choose(() => window.__aidocs?.editor?.getText().includes('第一段'))
  page.setDefaultTimeout(6000)
  const errors = []
  page.on('pageerror', (e) => errors.push(e.message))
  const loc = (name) => page.locator(name).first()
  const run = (fn) => page.evaluate(fn)
  const click = async (name) => {
    await loc(name).click()
    await wait(110)
  }
  const read = () => run(() => window.__aidocs.editor.state.doc.firstChild.attrs)
  const text = () => run(() => window.__aidocs.editor.getText().split(/\n+/))
  const drag = async (elem, dx, dy, cancel = false) => {
    const b = await loc(elem).boundingBox()
    assert(b, 'missing ' + elem)
    const x = b.x + b.width / 2,
      y = b.y + b.height / 2
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + dx, y + dy, { steps: 8 })
    if (cancel) await page.keyboard.press('Escape')
    await page.mouse.up()
    await wait(140)
  }
  await run(() => window.__aidocs.editor.commands.focus(2))
  await loc('.para-layout').waitFor()
  assert.equal(await loc('.rb-font-family').inputValue(), '宋体')
  await page.keyboard.press('Control+Shift+8')
  await loc('.show-marks').waitFor()
  await page.keyboard.press('Control+Shift+8')
  await click('button[aria-label="段落显示选项"]')
  assert.equal(await page.locator('.rb-paragraph-controls button').count(), 3)
  await click('.rb-paragraph-controls button:nth-child(2)')
  assert.equal(await loc('.para-layout').isVisible(), false)
  assert(await loc('.para-grip').isVisible())
  await click('.rb-paragraph-controls button:nth-child(2)')
  await click('.rb-paragraph-controls button:nth-child(3)')
  assert.equal(await loc('.para-grip').isVisible(), false)
  await click('.rb-paragraph-controls button:nth-child(3)')
  await click('button[aria-label="段落显示选项"]')
  await click('.para-layout')
  assert.equal(await page.locator('.para-knob').count(), 6)
  const before = await read()
  await drag('.para-knob.left', 36, 0, true)
  assert.equal((await read()).indentLeft, before.indentLeft)
  if (!(await loc('.para-knob.left').isVisible())) await click('.para-layout')
  for (const [name, prop, x, y] of [
    ['firstLine', 'indentFirstLine', 22, 0],
    ['left', 'indentLeft', 25, 0],
    ['hanging', 'indentFirstLine', 12, 0],
    ['right', 'indentRight', -28, 0],
    ['after', 'spaceAfter', 0, 11],
    ['before', 'spaceBefore', 0, -8],
  ]) {
    const old = await read()
    await drag('.para-knob.' + name, x, y)
    const value = (await read())[prop]
    assert(
      Number.isInteger(value) && value !== old[prop],
      'Expected integral spacing for ' + name + ', got ' + value,
    )
  }
  const final = await read()
  await click('.para-grip')
  await page.getByRole('button', { name: '下移一段', exact: true }).click()
  assert.deepEqual(await text(), [data[1], data[0], data[2]])
  await page.keyboard.press('Control+z')
  await wait(150)
  assert.deepEqual(await text(), data)
  assert.equal((await read()).indentLeft, final.indentLeft, 'Undo move should retain formatting')
  await run(() => window.__aidocs.editor.commands.focus(2))
  await wait(130)
  const target = await run(
    () =>
      window.__aidocs.editor.view.dom.querySelectorAll('p')[2].getBoundingClientRect().bottom - 2,
  )
  const gb = await loc('.para-grip').boundingBox()
  await drag('.para-grip', 87, target - (gb.y + gb.height / 2))
  assert.deepEqual(await text(), [data[1], data[2], data[0]])
  await run(() => window.__aidocs.save())
  const saved = await JSZip.loadAsync(await readFile(sample))
  const savedXml = await saved.file('word/document.xml').async('string')
  assert(
    savedXml.indexOf(data[0]) > savedXml.indexOf(data[2]) && savedXml.includes(data[1]),
    'Saved order mismatch',
  )
  for (const [key, attr] of Object.entries({
    left: 'indentLeft',
    right: 'indentRight',
    firstLine: 'indentFirstLine',
    before: 'spaceBefore',
    after: 'spaceAfter',
  })) {
    assert(
      savedXml.includes('w:' + key + '="' + final[attr] + '"'),
      'Missing ' + key + ' ' + final[attr],
    )
  }
  console.log('PASS paragraph handles, independent switches, undo, saved order and integral OOXML')
  const print = () =>
    app.evaluate(({ webContents }, url) => {
      const wc = webContents.getAllWebContents().find((o) => o.getURL() === url)
      if (!wc) throw Error('Editor no longer active')
      wc.send('menu:command', 'print')
    }, page.url())
  const modal = loc('.print-dialog')
  await run(() => {
    const ed = window.__aidocs.editor
    ed.commands.setContent(
      Array.from(
        { length: 144 },
        (_, i) => '<p>核验标记 ' + (i + 1) + ' 中国智造，惠及全球 0123</p>',
      ).join(''),
    )
    ed.commands.focus('end')
  })
  await page.waitForFunction(() => window.__aidocs.pagesSettled())
  await wait(500)
  await print()
  await modal.waitFor()
  await loc('.print-preview-zoom .pv-page').waitFor()
  const nav = loc('.print-preview-nav span')
  const numbers = (await nav.innerText()).split('/').map(Number)
  assert(numbers[1] >= 4, 'Expected multiple pages')
  assert.equal(numbers[0], numbers[1], 'Physical caret sheet')
  await modal.locator('input[type=number]').first().fill('3')
  await page.mouse.click(5, 5)
  await page.keyboard.press('Escape')
  assert(await modal.isVisible())
  assert.equal(await modal.locator('input[type=number]').first().inputValue(), '3')
  await run(() => {
    const sheets = document.querySelectorAll('.pagination-preview .pv-page')
    sheets[sheets.length - 1].setAttribute('data-reflow-test', 'updated')
  })
  await loc('.print-preview-zoom [data-reflow-test="updated"]').waitFor()
  await click('.print-preview-nav button:first-child')
  assert.equal(Number((await nav.innerText()).split('/')[0]), numbers[1] - 1)
  await click('.print-preview-nav button:last-child')
  await click('.print-dialog .modal-actions button:first-child')
  await modal.waitFor({ state: 'hidden' })
  assert.deepEqual(errors, [])
  console.log(
    'PASS print focus, explicit cancel, same-count preview redraw and navigation',
    numbers,
  )
  // Parse a fresh copy through a second tab to catch differences between the
  // serializer and the editor importer, without touching the user's files.
  const reopened = join(dir, 'roundtrip.docx')
  await writeFile(reopened, await readFile(sample))
  await home.evaluate((f) => window.aiOffice.openPath(f), reopened)
  const checkPage = await choose(
    () => window.__aidocs?.editor?.state?.doc?.lastChild?.textContent === '第一段 0123',
  )
  const roundtrip = await checkPage.evaluate(() => window.__aidocs.editor.state.doc.lastChild.attrs)
  for (const attr of [
    'indentLeft',
    'indentRight',
    'indentFirstLine',
    'spaceBefore',
    'spaceAfter',
  ]) {
    assert.equal(roundtrip[attr], final[attr], 'Reopen ' + attr)
  }
  console.log('PASS reopened paragraph order and all layout attributes')
} finally {
  if (app) await app.evaluate(({ app }) => app.exit(0)).catch(() => {})
  await wait(400)
  await rm(dir, { recursive: true, force: true, maxRetries: 5 })
}

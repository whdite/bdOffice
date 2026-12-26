import assert from 'node:assert/strict'
import { mkdtemp, rm, readFile, writeFile } from 'node:fs/promises'
import { join, dirname, resolve } from 'node:path'
import { tmpdir } from 'node:os'
import { createRequire } from 'node:module'
import { fileURLToPath } from 'node:url'
import { setTimeout as wait } from 'node:timers/promises'
import JSZip from 'jszip'
if (process.platform !== 'win32') {
  console.log('SKIP Windows DPI regression on this host')
  process.exit(0)
}
// Run with node tools/test-windows-word-dpi.mjs after building docs and shell.
// No system scaling changes, production profile or external font downloads.
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const { _electron } = require('playwright')
const cwd = join(root, 'apps/shell')
const { NODE_OPTIONS, ELECTRON_RUN_AS_NODE, ...env } = process.env
function verify(result, scale, expected, phase) {
  assert.equal(result.dpr, scale)
  assert.equal(result.paras, 124)
  assert.equal(result.bad, 0, phase + ' ' + scale + 'x ' + JSON.stringify(result.first))
  assert.equal(result.slots[0].map((c) => c.c).join(''), expected)
  assert(result.shrinks > 0, 'The narrow-line corpus must exercise active punctuation compression')
  for (let i = 4; i < result.slots.length; i += 4) {
    const distances = result.slots.slice(i, i + 4).map((row) => row[2].left - row[1].left)
    assert(Math.abs(distances[0] - distances[1]) < 0.2, 'Explicit zero spacing changed the advance')
    assert(
      Math.abs(distances[2] - distances[0] - 20 / 15) < 0.25,
      'Expanded character spacing lost',
    )
    assert(
      Math.abs(distances[3] - distances[0] + 10 / 15) < 0.25,
      'Condensed character spacing lost',
    )
  }
}
async function probe(scale) {
  const folder = await mkdtemp(join(tmpdir(), 'bdo-dpi-'))
  const profile = join(folder, 'profile')
  const sample = join(folder, 'sample.docx')
  const z = await JSZip.loadAsync(await readFile(join(cwd, 'build/shell-new/blank.docx')))
  const text = '序，该'
  const rows = []
  const emit = (face, sz, spacing, chars, right = 0) => {
    const tracking = spacing == null ? '' : '<w:spacing w:val="' + spacing + '"/>'
    rows.push(
      '<w:p><w:pPr><w:jc w:val="both"/><w:kinsoku/><w:overflowPunct/><w:ind w:right="' +
        right +
        '"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="' +
        face +
        '" w:eastAsia="' +
        face +
        '" w:hAnsi="' +
        face +
        '"/><w:sz w:val="' +
        sz +
        '"/>' +
        tracking +
        '</w:rPr><w:t>' +
        chars +
        '</w:t></w:r></w:p>',
    )
  }
  for (const face of ['宋体', '仿宋', '微软雅黑'])
    for (const size of [21, 28])
      for (const tracking of [null, 0, 20, -10]) emit(face, size, tracking, text)
  const baseCount = rows.length
  for (const part of [
    '序，该段文字',
    '排列顺序，该段文字',
    '排列顺序，，该段',
    '排列顺序、标点。该段',
  ])
    for (let width = 645; width < 1560; width += 37) emit('宋体', 21, null, part, 9026 - width)
  const original = await z.file('word/document.xml').async('string')
  z.file('word/document.xml', original.replace('<w:p/>', rows.join('')))
  const settings = await z.file('word/settings.xml').async('string')
  z.file(
    'word/settings.xml',
    settings
      .replace(/<w:characterSpacingControl\b[^>]*\/>/g, '')
      .replace(
        '</w:settings>',
        '<w:characterSpacingControl w:val="compressPunctuation"/></w:settings>',
      ),
  )
  await writeFile(sample, await z.generateAsync({ type: 'nodebuffer' }))
  let app
  try {
    app = await _electron.launch({
      cwd,
      executablePath: join(root, 'node_modules/electron/dist/electron.exe'),
      args: [
        '--force-device-scale-factor=' + scale,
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
      timeout: 24000,
    })
    async function find(expr) {
      for (let i = 0; i < 126; i++) {
        for (const p of app.context().pages())
          if (await p.evaluate(expr).catch(() => false)) return p
        await wait(110)
      }
      throw Error('Editor did not open the sample')
    }
    const home = await find(() => !!window.aiOffice?.openPath)
    await home.evaluate((f) => window.aiOffice.openPath(f), sample)
    const page = await find(() =>
      window.__aidocs?.editor?.state.doc.textContent.startsWith('序，该'),
    )
    const errors = []
    page.on('pageerror', (e) => errors.push(e.message))
    await page.evaluate(() => document.fonts.ready)
    await wait(650)
    const check = async () =>
      page.evaluate((count) => {
        const ed = window.__aidocs.editor,
          paras = ed.view.dom.querySelectorAll('p')
        const failures = [],
          slots = []
        for (let i = 0; i < paras.length; i++) {
          const para = paras[i]
          const walker = document.createTreeWalker(para, NodeFilter.SHOW_TEXT)
          const range = document.createRange()
          let n, prev
          const glyphs = []
          while ((n = walker.nextNode()))
            for (let j = 0; j < n.length; j++) {
              const ch = n.data[j]
              if (!/[\u3400-\u9fff，。、]/.test(ch)) continue
              range.setStart(n, j)
              range.setEnd(n, j + 1)
              const rect = range.getBoundingClientRect()
              const el = n.parentElement
              const size = parseFloat(getComputedStyle(el).fontSize)
              if (prev && Math.abs(prev.top - rect.top) < 2 && /[，。、]/.test(ch + prev.c)) {
                const distance = (rect.left - prev.left) / size
                if (distance < 0.34)
                  failures.push({
                    i,
                    text: para.innerText,
                    prev: prev.c,
                    ch,
                    distance,
                    html: para.innerHTML.slice(-418),
                  })
              }
              prev = { c: ch, top: rect.top, left: rect.left }
              glyphs.push({ ...prev, w: rect.width, size, ls: getComputedStyle(el).letterSpacing })
            }
          if (i < count) slots.push(glyphs)
        }
        return {
          dpr: devicePixelRatio,
          bad: failures.length,
          first: failures[0],
          slots,
          paras: paras.length,
          shrinks: ed.view.dom.querySelectorAll('.doc-cjkshrink').length,
        }
      }, baseCount)
    const initial = await check()
    verify(initial, scale, text, 'initial')
    await page.evaluate(() => {
      const ed = window.__aidocs.editor
      ed.commands.focus(3)
    })
    await page.keyboard.insertText('，')
    await wait(120)
    const double = await check()
    verify(double, scale, '序，，该', 'typing')
    await page.evaluate(() => window.__aidocs.editor.commands.setTextSelection(3))
    await page.keyboard.press('Backspace')
    await wait(150)
    const single = await check()
    verify(single, scale, text, 'Backspace')
    await page.evaluate(() => window.__aidocs.editor.commands.setTextSelection(3))
    await page.keyboard.insertText('，')
    await page.evaluate(() => window.__aidocs.editor.commands.setTextSelection(3))
    await page.keyboard.press('Delete')
    await wait(200)
    const forward = await check()
    verify(forward, scale, text, 'Delete')
    // At 125% this exact 1052-twip line used to place 该 only 0.4px
    // after the second comma. Also check the same paragraph through edits.
    const fragile = 85
    const focusPair = () =>
      page.evaluate((i) => {
        const ed = window.__aidocs.editor
        ed.commands.focus(ed.state.doc.resolve(0).posAtIndex(i, 0) + 1 + 5)
      }, fragile)
    await focusPair()
    await page.keyboard.press('Backspace')
    await wait(180)
    const narrow = () =>
      page.evaluate((i) => window.__aidocs.editor.state.doc.child(i).textContent, fragile)
    assert.equal(await narrow(), '排列顺序，该段')
    verify(await check(), scale, text, 'narrow Backspace')
    await page.keyboard.insertText('，')
    await wait(150)
    assert.equal(await narrow(), '排列顺序，，该段')
    verify(await check(), scale, text, 'narrow insert')
    await focusPair()
    await page.keyboard.press('Delete')
    await wait(130)
    assert.equal(await narrow(), '排列顺序，该段')
    verify(await check(), scale, text, 'narrow Delete')
    await page.keyboard.press('Control+z')
    await wait(120)
    verify(await check(), scale, text, 'narrow undo')
    // No-compression documents can still use hanging punctuation.
    await page.evaluate(() => {
      const ed = window.__aidocs.editor
      Object.assign(ed.storage.cjkPunctShrink, { enabled: false, hangPunct: true, kana: false })
      document.dispatchEvent(new Event('genoffice:doc-css'))
    })
    await wait(180)
    const hanging = await check()
    assert.equal(hanging.bad, 0, 'Hanging-only overlap ' + JSON.stringify(hanging.first))
    // Validate real ink coverage independent of the family spelling. The test
    // alias exists only in this page and references a Windows system face.
    if (scale === 1.25) {
      await page.evaluate(async () => {
        const testFace = new FontFace(
          'Vendor Probe Regular',
          'local("FangSong"),local("仿宋"),local("SimSun")',
        )
        await testFace.load()
        document.fonts.add(testFace)
      })
      const pick = async (name) => {
        await page.evaluate(() =>
          window.__aidocs.editor.commands.setTextSelection({ from: 1, to: 4 }),
        )
        await wait(80)
        const field = page.locator('input.rb-font-family').first()
        await field.fill(name)
        await field.press('Enter')
        await wait(145)
        return page.evaluate(() => {
          const style = window.__aidocs.editor.state.doc.firstChild.firstChild.marks.find(
            (m) => m.type.name === 'docTextStyle',
          )?.attrs
          return [style?.eastAsiaFont, style?.fontAscii]
        })
      }
      assert.deepEqual(await pick('OPPO SANS'), ['OPPO SANS', 'OPPO SANS'])
      assert.deepEqual(await pick('Vendor Probe Regular'), [
        'Vendor Probe Regular',
        'Vendor Probe Regular',
      ])
      assert.deepEqual(await pick('Arial'), ['Vendor Probe Regular', 'Arial'])
      console.log('PASS Chinese font selection, unknown local glyphs and Latin override')
    }
    assert.deepEqual(errors, [])
    console.log(
      'PASS',
      scale * 100 + '%',
      initial.paras,
      'paragraphs,',
      initial.shrinks,
      'punctuation adjustments, no overlaps',
    )
  } finally {
    if (app) await app.evaluate(({ app }) => app.exit(0)).catch(() => {})
    await wait(350)
    await rm(folder, { recursive: true, force: true, maxRetries: 6 })
  }
}
for (const scale of [1, 1.25, 1.5, 2]) await probe(scale)

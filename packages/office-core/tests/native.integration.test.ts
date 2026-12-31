import { localWindow } from '../src/line-window'
import { readSourceLines, withOfficeCore } from '../src'
import { afterEach, expect, it } from 'vitest'
import { mkdtemp, rm, writeFile, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { OfficeCore, type OfficeFormat } from '../src'

const binary =
  process.env.BDO_TEST_CORE_EXE ??
  fileURLToPath(
    new URL(
      '../../../apps/sheets/native/xlsx-engine/target/release/xlsx-sidecar' +
        (process.platform === 'win32' ? '.exe' : ''),
      import.meta.url,
    ),
  )
const workers: OfficeCore[] = []
function start() {
  const service = new OfficeCore({ executable: binary, mode: 'guard' })
  workers.push(service)
  return service
}
afterEach(() => {
  for (const s of workers.splice(0)) s.close()
})

async function example(format: OfficeFormat, broken = false) {
  const [ns, root, content] = (
    {
      docx: ['wordprocessingml', 'document', 'wordprocessingml.document'],
      xlsx: ['spreadsheetml', 'workbook', 'spreadsheetml.sheet'],
      pptx: ['presentationml', 'presentation', 'presentationml.presentation'],
    } as const
  )[format]
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/main.xml" ContentType="application/vnd.openxmlformats-officedocument.${content}.main+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="main.xml"/></Relationships>`,
  )
  zip.file(
    'main.xml',
    `<doc:${root} xmlns:doc="http://schemas.openxmlformats.org/${ns}/2006/main">${broken ? '<x:p>CUSTOMER NAME</x:p>' : ''}</doc:${root}>`,
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

it('reads valid and malformed workbook, document and presentation parts in the shipped executable', async () => {
  const service = start()
  for (const format of ['docx', 'xlsx', 'pptx'] as const) {
    const bytes = await example(format)
    const malformed = await example(format, true)
    await expect(service.inspect(format, bytes)).resolves.toMatchObject({
      status: 'checked',
      parts: 3,
    })
    await expect(service.inspect(format, malformed)).resolves.toMatchObject({
      status: 'invalid',
      issues: [{ code: 'unbound_prefix' }],
    })
    await expect(service.beforePublish('out.' + format, malformed)).rejects.toMatchObject({
      effect: 'not_applied',
    })
  }
  expect(service.counters().invalid).toBe(3)
})
it('validates a staged file without opening its destination or modifying the input', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'bdo-core-native-'))
  try {
    const stage = join(dir, '临时文件.tmp')
    const dest = join(dir, '保留原件.docx')
    const original = Buffer.from('preserve me')
    const bytes = await example('docx')
    await writeFile(stage, bytes)
    await writeFile(dest, original)
    const service = start()
    await service.beforePublish(dest, { staged: stage })
    await expect(
      service.beforePublish(join(dir, '图表.xlsx'), { staged: stage }),
    ).rejects.toMatchObject({
      effect: 'not_applied',
      report: { status: 'invalid' },
    })
    expect(await readFile(stage)).toEqual(bytes)
    expect(await readFile(dest)).toEqual(original)
    expect(service.counters()).toMatchObject({ checked: 1, invalid: 1 })
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})
it('keeps decisions available during package checks and never executes a suggested action', async () => {
  const service = start()
  const doc = await example('pptx')
  const [checks, answer] = await Promise.all([
    Promise.all(Array.from({ length: 5 }, () => service.inspect('pptx', doc))),
    service.decide([
      {
        kind: 'effect',
        input: {
          recovery: 'verify_effect',
          denied: false,
          changed: true,
          complete: true,
          isError: true,
          effect: 'unknown',
        },
      },
      {
        kind: 'schedule',
        input: {
          sessionActive: true,
          fileEntry: true,
          waitingFile: false,
          running: false,
          sessionBusy: false,
        },
      },
      { kind: 'recovery', input: 'external' },
    ]),
  ])
  expect(checks.every((c) => c.status === 'checked')).toBe(true)
  expect(answer.map((m) => m.value)).toEqual(['unknown', 'wait_editor', 'user_reconcile'])
})

it('uses byte windows without cutting UTF-16 pairs or normalizing unselected source text', async () => {
  const core = start()
  const lines = ['\uFEFF标题', '😀ab', '中文☕', 'X\rY', '', '尾声', '']
  const text = lines
    .map((line, i) => line + (i === lines.length - 1 ? '' : i % 2 ? '\n' : '\r\n'))
    .join('')
  const bytes = Buffer.from(text)
  const original = Buffer.from(bytes)
  let reads = 0
  for (let a = 1; a <= lines.length; a++) {
    for (let b = a; b <= lines.length; b++) {
      const selected = lines.slice(a - 1, b).join('\n')
      for (const limit of [0, 1, 2, 3, 5, 9, 100]) {
        const sliced = selected.slice(0, limit).replace(/[\ud800-\udbff]$/, '')
        const result = await core.readLines(bytes, a, b, limit)
        const expected = {
          status: 'range',
          text: sliced,
          lines: lines.length,
          truncated: sliced.length < selected.length,
        }
        expect(result).toEqual(expected)
        expect(localWindow(bytes, a, b, limit)).toEqual(expected)
        reads++
      }
    }
  }
  expect(core.counters().nativeReads).toBe(reads)
  expect(core.counters().fallbackReads).toBe(0)
  expect(bytes.equals(original)).toBe(true)
  await expect(withOfficeCore(core, () => readSourceLines(bytes, 8, 8, 10))).rejects.toThrow(
    'endLine <= 7',
  )
  const cancelled = new AbortController()
  cancelled.abort()
  await expect(core.readLines(bytes, 1, 1, 8, cancelled.signal)).rejects.toMatchObject({
    name: 'AbortError',
  })
}, 10000)

it('streams a large staged package to the real worker and preserves the host revision check', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'bdo-large-work-'))
  const temp = join(directory, 'pending.tmp'),
    out = join(directory, 'output.docx')
  const service = start()
  try {
    const zip = await JSZip.loadAsync(await example('docx'))
    const manifest = await zip.file('[Content_Types].xml')!.async('string')
    zip.file(
      '[Content_Types].xml',
      manifest.replace(
        '</Types>',
        '<Default Extension="bin" ContentType="application/octet-stream"/></Types>',
      ),
    )
    zip.file('word/media/demo.bin', Buffer.alloc(2 * 1024 * 1024 + 87))
    await writeFile(temp, await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' }))
    const recheck = await service.beforePublish(out, { staged: temp })
    expect(service.counters().checked).toBe(1)
    await recheck!()
    await writeFile(temp, 'changed')
    await expect(recheck!()).rejects.toMatchObject({ effect: 'not_applied' })
    await expect(readFile(out)).rejects.toMatchObject({ code: 'ENOENT' })
  } finally {
    await rm(directory, { recursive: true, force: true, maxRetries: 4 })
  }
})

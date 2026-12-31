import { atomicWriteVia } from '@genoffice/electron-utils/atomic-write'
import { watchFileRevision } from '@genoffice/office-core'
import { convertOfficeImport } from '@genoffice/file-parse/import-file'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, extname, join } from 'node:path'
import { PdfLoadError } from '@genoffice/pdf2docx'
import {
  FILE_CAPABILITIES,
  isWpsFormat,
  WPS_INTERCHANGE,
  wpsTargets,
} from '@genoffice/file-parse/file-types'
import { exportWithWps } from '../formats/wps-export'
import { rewriteDelimitedSource } from '@genoffice/xlsx-gateway/gateway/delimited-save'
import { flagBool, flagString, type ParsedArgs } from '../args'
import { csvToXlsx, sheetNameFromStem } from '../formats/csv'
import { convertHwp } from '../formats/hwp'
import { convertLegacyDoc } from '../formats/legacy-doc'
import { convertLegacyPpt } from '../formats/legacy-ppt'
import { convertOdp, convertOdt } from '../formats/odf'
import { convertPdf, type PdfTarget } from '../formats/pdf'
import { convertLegacyWorkbook, sheetToCsv } from '../formats/xlsx'
import { exportViaApp, type AppExportTarget } from '../formats/app-export'
import { htmlToMarkdown, markdownToDocx, markdownToHtml } from '../formats/markdown'
import { closeDocument, documentHtml, openDocument } from '../formats/docx'
import { extension, readInput, resolveInput, resolveOutput, writeOfficeOutput } from '../fs'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT } from '../result'
/** see the hwp branch below: the one format whose parser is an unauditable WASM black box */
const MAX_HWP_INPUT_BYTES = 512 * 1024 * 1024

/** Conversions that run in this process. */
const NODE_ROUTES: Record<string, readonly string[]> = {
  pdf: ['docx', 'pptx', 'xlsx', 'md'],
  ...Object.fromEntries(
    FILE_CAPABILITIES.flatMap((cap) =>
      cap.targetFormat ? cap.extensions.map((ext) => [ext, [cap.targetFormat!]]) : [],
    ),
  ),
  md: ['docx', 'html'],
  markdown: ['docx', 'html'],
  docx: ['md'],
  xlsx: ['csv', 'tsv'],
  xlsm: ['csv', 'tsv'],
}

/**
 * Conversions the BigDogOffice binary runs for us in its hidden headless-export
 * mode: anything that needs an app renderer (page layout for pdf, the Word
 * editor's HTML export, html2docx). Mirrors HEADLESS_TARGETS in the shell.
 */
const APP_ROUTES: Record<string, readonly AppExportTarget[]> = {
  pdf: ['html'],
  csv: ['pdf'],
  xls: ['pdf'],
  md: ['pdf'],
  markdown: ['pdf'],
  docx: ['pdf', 'html'],
  xlsx: ['pdf'],
  xlsm: ['pdf'],
  pptx: ['pdf'],
  html: ['pdf', 'docx', 'html'],
  htm: ['pdf', 'docx', 'html'],
}

const ROUTES: Record<string, readonly string[]> = Object.fromEntries(
  [...new Set([...Object.keys(NODE_ROUTES), ...Object.keys(APP_ROUTES)])].map((from) => [
    from,
    [...(NODE_ROUTES[from] ?? []), ...(APP_ROUTES[from] ?? []), ...wpsTargets(from)],
  ]),
)

function appTarget(from: string, to: string): AppExportTarget | null {
  const target = APP_ROUTES[from]?.find((t) => t === to)
  return target ?? null
}

export const convertCommand: CommandDef = {
  name: 'convert',
  summary:
    'Convert or export a document. Native .wps, .et and .dps copies require WPS Office for Windows.',
  usage: 'convert <file> --to <format> [--out <path>] [--force] [--password <pw>] [--sheet <name>]',
  options: [
    { name: 'to', value: 'format', description: 'target format: ' + describeRoutes() },
    { name: 'out', value: 'path', description: 'output file (default: same name, new extension)' },
    { name: 'force', description: 'overwrite an existing output file' },
    { name: 'password', value: 'pw', description: 'password for an encrypted PDF' },
    {
      name: 'sheet',
      value: 'name',
      description: 'xlsx→csv: worksheet to export (default: the active one)',
    },
    {
      name: 'neutralize-formulas',
      description:
        'xlsx→csv: prefix formula-like cells (a leading =, a function call behind @/+/-, DDE) with a text-marker apostrophe; off by default — ordinary data keeps its bytes',
    },
  ],
  async run(args, ctx) {
    const input = resolveInput(args.positionals[0], ctx)
    const from = extension(input)
    const to = flagString(args, 'to')?.toLowerCase()
    if (!to)
      throw new CliError(EXIT.usage, 'missing --to <format>', undefined, {
        reason: 'missing_argument',
      })
    const targets = ROUTES[from]
    if (!targets?.includes(to)) {
      throw new CliError(
        EXIT.usage,
        `cannot convert .${from} to .${to}`,
        { supported: describeRoutes() },
        { reason: 'unsupported', suggestion: 'pick a route from detail.supported' },
      )
    }
    // before run(): the sidecar and app routes write the output themselves
    const output = resolveOutput(flagString(args, 'out'), ctx, {
      fallback: join(dirname(input), `${basename(input, extname(input))}.${to}`),
      force: flagBool(args, 'force'),
      fresh: true,
    })
    if (samePath(input, output))
      throw new CliError(
        EXIT.usage,
        `output path must differ from the input: ${output}`,
        undefined,
        {
          reason: 'invalid_argument',
          suggestion: 'pass a different --out',
        },
      )
    const result = await run(input, from, to, output, args, ctx)
    if (result.bytes) {
      // A WPS round trip may take several seconds. Recheck the destination
      // and GUI-open protections immediately before committing its bytes.
      if (isWpsFormat(to))
        resolveOutput(output, ctx, { fresh: true, force: flagBool(args, 'force') })
      await writeOfficeOutput(output, result.bytes)
    }
    return {
      summary: `converted ${basename(input)} → ${basename(output)}`,
      outputPath: output,
      detail: result.detail,
    }
  },
}

function samePath(a: string, b: string): boolean {
  const real = (p: string) => {
    try {
      return realpathSync.native(p)
    } catch {
      return join(realpathSync.native(dirname(p)), basename(p))
    }
  }
  const [x, y] = [real(a), real(b)]
  return process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y
}

interface Produced {
  bytes?: Uint8Array
  detail: Record<string, unknown>
}

async function run(
  input: string,
  from: string,
  to: string,
  output: string,
  args: ParsedArgs,
  ctx: CommandContext,
): Promise<Produced> {
  if (isWpsFormat(to)) {
    if (extension(output) !== to) {
      throw new CliError(EXIT.usage, 'The WPS output extension must match --to.', undefined, {
        reason: 'invalid_argument',
      })
    }
    const standard = WPS_INTERCHANGE[to]
    const dir = mkdtempSync(join(dirname(output), '.bigdog-wps-'))
    try {
      // PDF, Markdown and HTML use exactly the same rendering/conversion paths as
      // ordinary exports. Only the intermediate snapshot is handed to WPS.
      const intermediate = join(dir, 'export.' + standard)
      const generated =
        from === standard
          ? { bytes: readInput(input), detail: {} }
          : await run(input, from, standard, intermediate, args, ctx)
      const bytes = await exportWithWps(generated.bytes ?? readInput(intermediate), to)
      return {
        bytes,
        detail: { ...generated.detail, via: 'wps-office', intermediate: standard, verified: true },
      }
    } finally {
      rmSync(dir, { recursive: true, force: true, maxRetries: 3 })
    }
  }
  if (isWpsFormat(from)) {
    if (extension(output) !== WPS_INTERCHANGE[from] || to !== WPS_INTERCHANGE[from])
      throw new CliError(EXIT.usage, 'Choose the matching Office extension.')
    const converted = await convertOfficeImport(input, { workbook: convertLegacyWorkbook })
    return { bytes: converted.bytes, detail: { via: 'wps-import', warnings: converted.warnings, originalPreserved: true } }
  }
  const password = flagString(args, 'password')
  if (from === 'pdf' && (to === 'md' || to === 'html')) {
    return convertPdfViaDocx(input, to, output, password, ctx)
  }
  const viaApp = appTarget(from, to)
  if (viaApp) {
    const r = await exportViaApp(input, viaApp, output, { env: ctx.env, log: ctx.log })
    return { detail: { via: 'bigdogoffice --headless-export', summary: r.summary } }
  }
  if (from === 'pdf') {
    const r = await convertPdfOrThrow(input, to as PdfTarget, password, ctx)
    return { bytes: r.bytes, detail: { pages: r.pages, warnings: r.warnings } }
  }
  if (from === 'md' || from === 'markdown') {
    const text = Buffer.from(readInput(input)).toString('utf-8')
    const title = basename(input, extname(input))
    if (to === 'html') {
      return { bytes: Buffer.from(await markdownToHtml(text, title), 'utf-8'), detail: { title } }
    }
    return { bytes: await markdownToDocx(text, { file: input, ctx }), detail: { title } }
  }
  if (from === 'csv' || from === 'tsv') {
    const sheet = sheetNameFromStem(basename(input, extname(input)))
    return {
      bytes: await csvToXlsx(readInput(input), sheet, from === 'tsv' ? '\t' : undefined),
      detail: { sheet },
    }
  }
  if (to === 'csv' || to === 'tsv') {
    const { csv, ...detail } = await sheetToCsv(input, {
      sheet: flagString(args, 'sheet'),
      neutralizeFormulas: flagBool(args, 'neutralize-formulas'),
    })
    // UTF-8 BOM, as the app writes it, so Excel opens the file without a wizard
    return {
      bytes:
        to === 'tsv'
          ? rewriteDelimitedSource(undefined, csv, {
              extension: 'tsv',
              preserveCoordinates: false,
              changed: () => true,
              maxChars: 64_000_000,
            })
          : Buffer.from('\ufeff' + csv, 'utf-8'),
      detail,
    }
  }
  if (to === 'md') return docxToMarkdown(readInput(input), ctx)
  if (from === 'odt' || from === 'ott') {
    const r = await convertOdt(readInput(input))
    return { bytes: r.bytes, detail: r.detail }
  }
  if (from === 'hwpx' || from === 'hwp') {
    // Binary HWP goes into the rhwp WASM module as one whole buffer, whose
    // memory and CPU behavior on hostile input is not auditable here — the
    // size cap is the guard this side can apply. Aligned with the app's
    // 512 MB open cap for .docx (docs-main MAX_OPEN_BYTES).
    const bytes = readInput(input)
    if (bytes.byteLength > MAX_HWP_INPUT_BYTES) {
      throw new CliError(
        EXIT.conversion,
        `input .hwp is larger than the 512 MB cap (${Math.ceil(bytes.byteLength / (1024 * 1024))} MB)`,
        { reason: 'input-too-large' },
      )
    }
    const r = await convertHwp(bytes)
    return { bytes: r.bytes, detail: r.detail }
  }
  if (from === 'odp' || from === 'otp') {
    const r = await convertOdp(readInput(input))
    return { bytes: r.bytes, detail: r.detail }
  }
  if (from === 'doc' || from === 'dot') {
    const r = await convertLegacyDoc(readInput(input))
    return { bytes: r.bytes, detail: r.detail }
  }
  if (from === 'ppt') {
    const r = await convertLegacyPpt(readInput(input))
    return { bytes: r.bytes, detail: r.detail }
  }
  // Legacy converters write to a path. Publish their result only after
  // the same package and revision checks as in-memory Office writers.
  const currentSource = await watchFileRevision(input)
  const currentOutput = await watchFileRevision(output)
  const r = await atomicWriteVia(
    output,
    (stage) => convertLegacyWorkbook(input, stage),
    async () => {
      await currentSource()
      await currentOutput()
      resolveOutput(output, ctx, { fresh: true, force: flagBool(args, 'force') })
    },
  )
  const audit = r.formulaAudit
  if (audit && audit.status !== 'verified' && audit.status !== 'no_formulas') {
    ctx.warn({
      code: 'formula_verification_incomplete',
      message: `Legacy conversion: ${audit.stale} stale, ${audit.skipped} skipped and ${audit.unverified} unverified formulas. Review before using totals.`,
    })
  }
  return { detail: { sheets: r.sheets, cells: r.cells, ...(audit ? { formulaAudit: audit } : {}) } }
}

function describeRoutes(): string {
  return Object.entries(ROUTES)
    .map(([from, tos]) => `${from}→${tos.join('/')}`)
    .join(', ')
}

async function docxToMarkdown(docx: Uint8Array, ctx: CommandContext): Promise<Produced> {
  const doc = await openDocument(docx)
  try {
    const exported = documentHtml(doc)
    const markdown = await htmlToMarkdown(exported.html)
    if (exported.skipped.images > 0) {
      ctx.warn({
        code: 'images_dropped',
        message: `${exported.skipped.images} image(s) have no Markdown form and were dropped`,
        suggestion: 'use `genoffice docs read --html` when the images matter',
      })
    }
    return {
      bytes: Buffer.from(markdown.replace(/\n{3,}/g, '\n\n').trimEnd() + '\n', 'utf-8'),
      detail: {
        blocks: doc.editor.state.doc.childCount,
        skipped: exported.skipped,
        formulas_as_text: exported.formulasAsText,
      },
    }
  } finally {
    closeDocument(doc)
  }
}

/**
 * PDF → Markdown / HTML goes through the Word reconstruction: pdf2docx
 * rebuilds paragraphs, headings, lists and tables, then the docx routes
 * serialize them. Markdown stays in-process; HTML needs the Word editor's
 * exporter, so the intermediate .docx is handed to the app from a temp dir.
 */
async function convertPdfViaDocx(
  input: string,
  to: 'md' | 'html',
  output: string,
  password: string | undefined,
  ctx: CommandContext,
): Promise<Produced> {
  const pdf = await convertPdfOrThrow(input, 'docx', password, ctx)
  const via = { pages: pdf.pages, warnings: pdf.warnings, intermediate: 'docx' }
  if (to === 'md') {
    const md = await docxToMarkdown(pdf.bytes, ctx)
    return { bytes: md.bytes, detail: { ...via, ...md.detail } }
  }
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-convert-'))
  const docxPath = join(dir, `${basename(input, extname(input))}.docx`)
  try {
    writeFileSync(docxPath, pdf.bytes)
    const r = await exportViaApp(docxPath, 'html', output, { env: ctx.env, log: ctx.log })
    return { detail: { ...via, via: 'genoffice --headless-export', summary: r.summary } }
  } finally {
    try {
      rmSync(dir, { recursive: true, force: true })
    } catch (err) {
      ctx.log(`could not remove temp dir ${dir}: ${String(err)}`)
    }
  }
}

async function convertPdfOrThrow(
  input: string,
  target: PdfTarget,
  password: string | undefined,
  ctx: CommandContext,
) {
  try {
    return await convertPdf(readInput(input), target, {
      password,
      onProgress: (page, total) => ctx.log(`page ${page}/${total}`),
    })
  } catch (err) {
    if (err instanceof PdfLoadError) {
      const code = err.code === 'password-required' ? EXIT.file : EXIT.conversion
      throw new CliError(code, err.message, { reason: err.code })
    }
    throw err
  }
}

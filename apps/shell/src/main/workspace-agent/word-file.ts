import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { ToolExecution } from '@genoffice/agent-core'
import { PDFDocument } from 'pdf-lib'
import { cliErrorMessage, type CliRunner } from '../mcp/cli-runner'

/** The CLI owns its DOM in a child process. Workspace sessions keep the authoritative staged bytes. */
export class OfficeFileExecutor {
  constructor(private readonly runner: CliRunner) {}

  private async temporary<T>(run: (dir: string) => Promise<T>): Promise<T> {
    const dir = await mkdtemp(join(tmpdir(), 'bigdog-office-'))
    try {
      return await run(dir)
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  }

  create(
    content: string,
    format: 'md' | 'html',
    signal?: AbortSignal,
    instruction?: string,
  ): Promise<Uint8Array> {
    return this.temporary(async (dir) => {
      const src = join(dir, 'source.' + format),
        out = join(dir, 'created.docx')
      await writeFile(src, content)
      const args = ['create', '--type', 'docx', '--from', src, '--out', out]
      if (instruction) {
        const brief = join(dir, 'brief.txt')
        await writeFile(brief, instruction)
        args.push('--word-brief', brief)
      }
      const run = await this.runner.run(args, {
        cwd: dir,
        signal,
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!run.ok) throw new Error(cliErrorMessage(run))
      return readFile(out)
    })
  }

  /** Preserve the original OOXML package; the CLI applies all changes or publishes nothing. */
  async reviseCopy(
    source: Uint8Array,
    replacements: unknown,
    insertions: unknown,
    signal?: AbortSignal,
  ) {
    const ops: Record<string, unknown>[] = []
    if (
      !Array.isArray(replacements) ||
      !Array.isArray(insertions) ||
      replacements.length + insertions.length > 128
    )
      throw Error('Use up to 128 copy edits.')
    const validIndex = (i: unknown) => typeof i === 'number' && Number.isSafeInteger(i) && i >= 0
    for (const item of replacements) {
      if (
        !item ||
        typeof item.find !== 'string' ||
        !item.find ||
        typeof item.replace !== 'string' ||
        item.find === item.replace ||
        (item.blockIndex !== undefined && !validIndex(item.blockIndex))
      )
        throw Error('Use a nonempty, distinct literal replacement and a valid optional blockIndex.')
      ops.push({
        op: 'findReplace',
        find: item.find,
        replace: item.replace,
        matchCase: true,
        ...(item.blockIndex !== undefined ? { target: { blockIndexes: [item.blockIndex] } } : {}),
      })
    }
    // Group by the original anchors and insert from the bottom to avoid shifting later targets.
    const anchors = new Map<number, string[]>()
    for (const item of insertions) {
      if (
        !item ||
        !validIndex(item.afterBlockIndex) ||
        typeof item.text !== 'string' ||
        !item.text.trim()
      )
        throw Error('Provide afterBlockIndex and plain paragraph text.')
      const text = item.text
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
      const list = anchors.get(item.afterBlockIndex) ?? []
      list.push('<p>' + text + '</p>')
      anchors.set(item.afterBlockIndex, list)
    }
    for (const [afterBlockIndex, parts] of [...anchors].sort(([a], [b]) => b - a))
      ops.push({ op: 'insert_content', afterBlockIndex, html: parts.join('') })
    if (!ops.length) return source
    return this.temporary(async (dir) => {
      const file = join(dir, 'source.docx'),
        out = join(dir, 'copy.docx')
      await writeFile(file, source)
      const run = await this.runner.run(['docs', 'apply', file, '--ops', '-', '--out', out], {
        cwd: dir,
        signal,
        input: JSON.stringify(ops),
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!run.ok || run.json?.status !== 'ok') throw new Error(cliErrorMessage(run))
      const batch = run.json.detail?.batch as { applied?: number; failed?: number } | undefined
      if (batch?.applied !== ops.length || batch.failed)
        throw Error('The native editor did not verify all copy edits.')
      return readFile(out)
    })
  }

  /** Inspect the current staged bytes, including charts created before save.
   * The temp path and cell data never go into the chart inventory. */
  sheetCharts(bytes: Uint8Array, signal?: AbortSignal) {
    return this.temporary(async (dir) => {
      const file = join(dir, 'inspect.xlsx')
      await writeFile(file, bytes)
      const result = await this.runner.run(['info', file], {
        cwd: dir,
        signal,
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!result.ok || result.json?.status !== 'ok') throw Error(cliErrorMessage(result))
      const charts = result.json.detail?.charts
      return Array.isArray(charts) ? charts.slice(0, 100) : []
    })
  }

  /** Use one whitelisted DSL operation on a private copy. The session remains the sole publisher. */
  sheetOperation(bytes: Uint8Array, command: Record<string, unknown>, signal?: AbortSignal) {
    const {
      sheet,
      kind,
      name,
      range,
      chartPath,
      chartType,
      title,
      legend,
      seriesColors,
      trendlines,
      dataRange,
      anchorCell,
      order,
      byColumn,
      hasHeader,
      action,
      column,
      values,
    } = command
    let op: Record<string, unknown>
    switch (kind) {
      case 'insert_sheet':
        op = { op: 'add_sheet', name }
        break
      case 'delete_sheet':
        op = { op: 'delete_sheet', sheet }
        break
      case 'create_chart':
        op = { op: 'add_chart', sheet, chartType, dataRange, title, anchorCell, trendlines }
        break
      case 'edit_chart':
        op = { op: 'edit_chart', chartPath, chartType, title, legend, seriesColors, trendlines }
        break
      case 'sort':
        op = { op: 'sort_range', sheet, range, byColumn, order, hasHeader }
        break
      case 'filter':
        op =
          action === 'clear'
            ? { op: 'clear_filter', sheet }
            : action === 'criteria'
              ? { op: 'set_filter_criteria', sheet, column, values }
              : { op: 'set_filter', sheet, range }
        break
      default:
        throw new Error('Unsupported workbook operation.')
    }
    return this.temporary(async (dir) => {
      const file = join(dir, 'source.xlsx'),
        out = join(dir, 'edited.xlsx')
      await writeFile(file, bytes)
      const run = await this.runner.run(['sheet', 'apply', file, '--ops', '-', '--out', out], {
        cwd: dir,
        signal,
        input: JSON.stringify([op]),
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!run.ok || run.json?.status !== 'ok') throw new Error(cliErrorMessage(run))
      const batch = run.json.detail?.batch as { applied?: number; failed?: number } | undefined
      if (batch?.applied !== 1 || batch.failed)
        throw Error('No complete spreadsheet receipt. Original preserved.')
      const edited = await readFile(out)
      return {
        ok: true,
        changed: edited.equals(bytes) ? 0 : 1,
        description: run.json.summary,
        bytes: edited,
      }
    })
  }

  /** A cache refresh is private until the caller rechecks its disk version and publishes. */
  recalculate(bytes: Uint8Array, signal?: AbortSignal) {
    return this.temporary(async (dir) => {
      const input = join(dir, 'before.xlsx'),
        out = join(dir, 'verified.xlsx')
      await writeFile(input, bytes)
      const run = await this.runner.run(['sheet', 'recalc', input, '--out', out], {
        cwd: dir,
        signal,
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!run.ok || run.json?.status !== 'ok' || !run.json.detail)
        throw new Error(cliErrorMessage(run))
      const { formulas, recalculated, errors, uncomputed, disagreed, spills } = run.json.detail
      if (
        typeof formulas !== 'number' ||
        !Number.isSafeInteger(formulas) ||
        formulas < 1 ||
        typeof recalculated !== 'number' ||
        !errors ||
        typeof errors !== 'object' ||
        Object.keys(errors).length ||
        [uncomputed, disagreed, spills].some((list) => !Array.isArray(list) || list.length)
      )
        throw Error(
          'Workbook formula verification failed. Not published. Inspect and repair these formulas: ' +
            JSON.stringify({ errors, uncomputed, disagreed, spills }).slice(0, 1200),
        )
      signal?.throwIfAborted()
      return { bytes: await readFile(out), formulas, recalculated }
    })
  }

  /** Reuse the native CLI reader against the staged package, never a stale disk path. */
  sheetFormats(bytes: Uint8Array, sheet: string, range?: string) {
    return this.temporary(async (dir) => {
      const file = join(dir, 'source.xlsx')
      await writeFile(file, bytes)
      const run = await this.runner.run(
        [
          'sheet',
          'read',
          file,
          '--sheet',
          sheet,
          ...(range ? ['--range', range] : []),
          '--formats',
        ],
        { cwd: dir, env: { GENOFFICE_ALLOWED_ROOTS: dir } },
      )
      if (!run.ok || run.json?.status !== 'ok' || !run.json.detail)
        throw new Error(cliErrorMessage(run))
      return {
        text: JSON.stringify(run.json.detail),
        truncated: run.json.detail.truncated === true,
      }
    })
  }

  renderPages(bytes: Uint8Array, signal?: AbortSignal): Promise<number> {
    return this.temporary(async (dir) => {
      const file = join(dir, 'render.docx'),
        out = join(dir, 'render.pdf')
      await writeFile(file, bytes)
      const run = await this.runner.run(['convert', file, '--to', 'pdf', '--out', out], {
        cwd: dir,
        signal,
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!run.ok) throw new Error(cliErrorMessage(run))
      return (await PDFDocument.load(await readFile(out))).getPageCount()
    })
  }

  execute(bytes: Uint8Array, name: string, input: Record<string, unknown>, signal?: AbortSignal) {
    return this.temporary(async (dir) => {
      const file = join(dir, 'source.docx'),
        out = join(dir, 'edited.docx')
      await writeFile(file, bytes)
      const run = await this.runner.run(['docs', 'tool', file, '--ops', '-', '--out', out], {
        cwd: dir,
        input: JSON.stringify({ name, input }),
        signal,
        env: { GENOFFICE_ALLOWED_ROOTS: dir },
      })
      if (!run.ok || run.json?.status !== 'ok') throw new Error(cliErrorMessage(run))
      const result = run.json.detail?.result as ToolExecution | undefined
      if (!result || typeof result.output !== 'string')
        throw new Error('Missing Word tool receipt.')
      if (result.isError) return { result: { ...result, effect: 'not_applied' as const } }
      return {
        result,
        bytes: result.effect === 'applied' || result.mutated ? await readFile(out) : undefined,
      }
    })
  }
}

export { OfficeFileExecutor as WordFileExecutor }

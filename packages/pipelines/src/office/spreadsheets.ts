import JSZip from 'jszip'
import { posix } from 'node:path'
import {
  X,
  R,
  child,
  children,
  tags,
  openPackage,
  part,
  escape,
  packed,
  type Plan,
  type Result,
  type Input,
} from './package'

type Cell = {
  t: string
  value: string
  fmt?: string
  formula?: string
  hasCache?: boolean
  complex?: boolean
}
type Row = { cells: Map<string, Cell>; source: string; number: number; columns: string[] }
const letter = (col: number): string =>
  col > 26
    ? letter(Math.floor((col - 1) / 26)) + String.fromCharCode(65 + ((col - 1) % 26))
    : String.fromCharCode(64 + col)
const index = (key: string) =>
  [...key.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0)
const str = (value: string): Cell => ({ t: 'inlineStr', value })
const rich = (c: Element) =>
  tags(c, X, 't')
    .map((t) => t.textContent ?? '')
    .join('')
const builtin: Record<number, string> = {
  14: 'yyyy-mm-dd',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'yyyy-mm-dd h:mm',
  49: '@',
}
function headerAliases(input: string) {
  const aliases = new Map<string, string>()
  for (const item of input.split(/[\n,，;；]/).filter((s) => s.trim())) {
    const pair = item.split(/[=＝]/).map((s) => s.trim())
    if (pair.length !== 2 || !pair[0] || !pair[1]) throw Error('表头映射请使用「原列名=目标列名」')
    aliases.set(pair[0], pair[1])
  }
  return aliases
}
function plain(c: Cell) {
  return c.value.trim()
}
function cellValue(c: Element, strings: string[], formats: (string | undefined)[]): Cell {
  const t = c.getAttribute('t') || 'n'
  const raw = child(c, X, 'v')?.textContent
  const value = t === 'inlineStr' ? rich(c) : t === 's' ? strings[Number(raw)] : (raw ?? '')
  if (value === undefined) throw Error('共享字符串丢失，请先修复工作簿')
  const result: Cell = { t: ['str', 's', 'inlineStr'].includes(t) ? 'inlineStr' : t, value }
  if (!['inlineStr', 'b', 'n', 'e', 'd'].includes(result.t)) throw Error('不支持的单元格类型 ' + t)
  const fmt = formats[Number(c.getAttribute('s') || 0)]
  if (fmt) result.fmt = fmt
  const f = child(c, X, 'f')
  if (f) {
    result.formula = f.textContent || ''
    result.hasCache = raw !== undefined && raw !== null && (raw !== '' || t === 'str')
    result.complex = !!f.getAttribute('t') && f.getAttribute('t') !== 'normal'
  }
  return result
}
async function collect(
  input: Input,
  plan: Plan,
  output: Row[],
  known: Set<string>,
  calendar: Set<boolean>,
) {
  const zip = await openPackage(input.data, 'xlsx')
  const book = await part(zip, 'xl/workbook.xml')
  calendar.add(/^(true|1)$/.test(tags(book, X, 'workbookPr')[0]?.getAttribute('date1904') ?? ''))
  if (calendar.size > 1) throw Error('日期基准不一致（1900 和 1904），请先统一日期系统')
  const rel = await part(zip, 'xl/_rels/workbook.xml.rels')
  const paths = new Map(
    Array.from(rel.getElementsByTagNameNS('*', 'Relationship'))
      .filter((r) => r.getAttribute('TargetMode') !== 'External')
      .map((e) => [e.getAttribute('Id'), e.getAttribute('Target') || '']),
  )
  const strings = zip.file('xl/sharedStrings.xml')
    ? tags(await part(zip, 'xl/sharedStrings.xml'), X, 'si').map(rich)
    : []
  const styles = zip.file('xl/styles.xml') ? await part(zip, 'xl/styles.xml') : null
  const fmt = new Map(
    styles
      ? tags(styles, X, 'numFmt').map((c) => [
          Number(c.getAttribute('numFmtId')),
          c.getAttribute('formatCode') || '',
        ])
      : [],
  )
  const xfs = styles && tags(styles, X, 'cellXfs')[0]
  const formats = xfs
    ? children(xfs, X, 'xf').map((x) => {
        const id = Number(x.getAttribute('numFmtId') || 0)
        return fmt.get(id) ?? builtin[id] ?? (id >= 1 && id <= 163 ? '#builtin:' + id : undefined)
      })
    : []
  const names = tags(book, X, 'sheet')
  const wanted = plan.sheet?.trim()
  const sheets =
    wanted === '*'
      ? names.filter((x) => !['hidden', 'veryHidden'].includes(x.getAttribute('state') || ''))
      : wanted
        ? names.filter((x) => x.getAttribute('name') === wanted)
        : names.slice(0, 1)
  if (!sheets.length) throw Error(input.name + ' 没有找到要处理的工作表')
  const header = plan.header ?? 1,
    aliases = headerAliases(plan.aliases ?? '')
  if (!Number.isInteger(header) || header < 1 || header > 1048576)
    throw Error('请指定正确的表头行号')
  for (const sheet of sheets) {
    const path = paths.get(sheet.getAttributeNS(R, 'id'))
    if (!path) throw Error('工作表关系缺失')
    const file = posix.resolve('/xl', path.replace(/\\/g, '/')).slice(1)
    if (!file.startsWith('xl/worksheets/')) throw Error('仅支持普通工作表')
    const doc = await part(zip, file)
    const source = input.name + ' / ' + sheet.getAttribute('name')
    const columns: string[] = []
    let found = false,
      ordinal = 0
    for (const row of tags(doc, X, 'row')) {
      ordinal = Number(row.getAttribute('r') || ordinal + 1)
      const n = ordinal
      if (n < header) continue
      const cells = new Map<string, Cell>()
      let col = 0
      for (const cell of children(row, X, 'c')) {
        const id = /^([A-Z]+)[0-9]+$/i.exec(cell.getAttribute('r') || '')
        col = id ? index(id[1]!) : col + 1
        if (col < 1 || col > 16384) throw Error('列号无效')
        const val = cellValue(cell, strings, formats)
        if (!val.value && val.formula === undefined) continue
        if (n === header) {
          const key = aliases.get(plain(val)) || plain(val)
          if (!key) continue
          if (columns.includes(key))
            throw Error(source + ' 的表头「' + key + '」重复，请先区分列名')
          columns[col - 1] = key
          known.add(key)
          found = true
        } else {
          const key = columns[col - 1]
          if (!key)
            throw Error(source + ' 第 ' + n + ' 行 ' + letter(col) + ' 列存在数据但没有表头')
          cells.set(key, val)
        }
      }
      if (n > header && cells.size) output.push({ cells, source, columns, number: n })
      if (output.length > 150000 || known.size > 1024)
        throw Error('请分批处理，单批最多 15 万行、1024 列')
    }
    if (!found) throw Error(source + ' 未找到表头，请检查行号')
  }
}
// Only same-row references can be moved across unrelated input tables without
// reconstructing an external calculation graph. Never invent missing cached values.
function moveFormula(c: Cell, row: Row, targetRow: number, headers: string[]): Cell {
  if (c.formula === undefined) return c
  let valid = !c.complex && !!c.formula
  const fail = () =>
    Error(
      row.source +
        ' 第 ' +
        row.number +
        ' 行含跨行、外部或复杂公式。请核对原表后明确选择「仅取缓存值」。',
    )
  if (!valid || /[!\[\]@;{}"']/.test(c.formula)) throw fail()
  // A range is safe only if the header remap preserves all its columns in order.
  for (const m of c.formula.matchAll(/\$?([a-z]{1,3})\$?\d+\s*:\s*\$?([a-z]{1,3})\$?\d+/gi)) {
    const first = index(m[1]!),
      last = index(m[2]!)
    if (first > last || last > row.columns.length) throw fail()
    const pos = headers.indexOf(row.columns[first - 1]!)
    for (let j = first; j <= last; j++)
      if (!row.columns[j - 1] || headers.indexOf(row.columns[j - 1]!) !== pos + j - first)
        throw fail()
  }
  if (c.formula.replace(/\$?[a-z]{1,3}\$?\d+\s*:\s*\$?[a-z]{1,3}\$?\d+/gi, '').includes(':'))
    throw fail()
  const expression = c.formula.replace(
    /(\$?)([a-z]{1,3})(\$?)(\d+)(?![a-z0-9_(])/gi,
    (_, ac: string, letters: string, ar: string, n: string) => {
      const original = row.columns[index(letters) - 1]
      const col = original ? headers.indexOf(original) : -1
      if (Number(n) !== row.number || col < 0) {
        valid = false
        return ''
      }
      return ac + letter(col + 1) + ar + targetRow
    },
  )
  const rest = expression
    .replace(/\$?[a-z]{1,3}\$?\d+/gi, '')
    .replace(
      /\b(?:SUM|AVERAGE|COUNT|IF|MAX|MIN|ABS|ROUND|ROUNDUP|ROUNDDOWN|IFERROR|AND|OR|NOT|INT|MOD|PRODUCT)\s*(?=\()/gi,
      '',
    )
  if (!valid || /[^\d+\-*/.%(),=><:\s]/.test(rest)) throw fail()
  return { ...c, formula: expression }
}
function cleanName(name: string) {
  return (
    name
      .normalize('NFC')
      .replace(/[\\/:*?"<>|\x00-\x1f]/g, '_')
      .slice(0, 72)
      .replace(/[ .]+$/, '') || '空白'
  )
}
function normaliseFormula(c: Cell, row: Row, n: number, headers: string[], plan: Plan) {
  if (c.formula === undefined) return c
  if (plan.formula === 'values') {
    if (!c.hasCache)
      throw Error(
        row.source + ' 第 ' + row.number + ' 行存在没有计算结果的公式，请先在表格中重算并保存。',
      )
    const out = { ...c }
    delete out.formula
    return out
  }
  return moveFormula(c, row, n, headers)
}
function render(c: Cell, i: number, n: number, styles: string[]) {
  const ref = letter(i + 1) + n
  if (c.fmt && !styles.includes(c.fmt)) styles.push(c.fmt)
  const style = c.fmt ? ' s="' + (styles.indexOf(c.fmt) + 1) + '"' : ''
  const v = escape(c.value)
  if (c.t === 'inlineStr' && !c.formula)
    return (
      '<c r="' +
      ref +
      '" t="inlineStr"' +
      style +
      '><is><t xml:space="preserve">' +
      v +
      '</t></is></c>'
    )
  const t = c.t === 'inlineStr' ? 'str' : c.t
  return (
    '<c r="' +
    ref +
    '" t="' +
    t +
    '"' +
    style +
    '>' +
    (c.formula ? '<f>' + escape(c.formula) + '</f>' : '') +
    (c.value !== '' || t === 'str' ? '<v>' + v + '</v>' : '') +
    '</c>'
  )
}
async function outputFile(
  rows: Row[],
  fields: string[],
  plan: Plan,
  date1904: boolean,
  name: string,
): Promise<Result> {
  const zip = new JSZip()
  const xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
  const sourceColumn = plan.mode === 'merge'
  let title = '来源文件及工作表'
  while (fields.includes(title)) title += '_'
  const headers = sourceColumn ? [...fields, title] : fields
  const styles: string[] = []
  let formulas = 0
  const grid = rows.map((row, k) => {
    const line = fields.map((field) => {
      const c = row.cells.get(field)
      if (!c) return undefined
      if (c.formula !== undefined) formulas++
      return normaliseFormula(c, row, k + 2, fields, plan)
    })
    if (sourceColumn) line.push(str(row.source))
    return line
  })
  grid.unshift(headers.map(str))
  const rowsXml = grid
    .map(
      (row, i) =>
        '<row r="' +
        (i + 1) +
        '">' +
        row.map((c, j) => (c ? render(c, j, i + 1, styles) : '')).join('') +
        '</row>',
    )
    .join('')
  if (rowsXml.length > 60 * 1024 * 1024) throw Error('输出表过大，请减少文件或分组处理')
  const end = letter(headers.length) + grid.length
  const sheet =
    '<worksheet xmlns="' +
    X +
    '"><dimension ref="A1:' +
    end +
    '"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="' +
    headers.length +
    '" width="20" customWidth="1"/></cols><sheetData>' +
    rowsXml +
    '</sheetData><autoFilter ref="A1:' +
    end +
    '"/></worksheet>'
  const fids = styles.map((fmt, i) => (/^#builtin:\d+$/.test(fmt) ? Number(fmt.slice(9)) : 164 + i))
  const custom = styles.flatMap((fmt, i) =>
    fids[i]! < 164 ? [] : ['<numFmt numFmtId="' + fids[i] + '" formatCode="' + escape(fmt) + '"/>'],
  )
  const xf = (id: number) =>
    '<xf numFmtId="' + id + '" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
  const style =
    '<styleSheet xmlns="' +
    X +
    '"><numFmts count="' +
    custom.length +
    '">' +
    custom.join('') +
    '</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="' +
    (styles.length + 1) +
    '">' +
    [0, ...fids].map(xf).join('') +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
  function put(path: string, content: string) {
    zip.file(path, xmlHead + content)
  }
  put(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      [
        ['workbook.xml', 'sheet.main'],
        ['styles.xml', 'styles'],
        ['worksheets/sheet1.xml', 'worksheet'],
      ]
        .map(([p, t]) => '<Override PartName="/xl/' + p + '" ContentType="' + ct + t + '+xml"/>')
        .join('') +
      '</Types>',
  )
  const rel = (num: number, kind: string, target: string) =>
    '<Relationship Id="rId' + num + '" Type="' + R + '/' + kind + '" Target="' + target + '"/>'
  put(
    '_rels/.rels',
    '<Relationships xmlns="' +
      ns +
      '">' +
      rel(1, 'officeDocument', 'xl/workbook.xml') +
      '</Relationships>',
  )
  put(
    'xl/_rels/workbook.xml.rels',
    '<Relationships xmlns="' +
      ns +
      '">' +
      rel(1, 'worksheet', 'worksheets/sheet1.xml') +
      rel(2, 'styles', 'styles.xml') +
      '</Relationships>',
  )
  put(
    'xl/workbook.xml',
    '<workbook xmlns="' +
      X +
      '" xmlns:r="' +
      R +
      '"><workbookPr date1904="' +
      (date1904 ? 1 : 0) +
      '"/><sheets><sheet name="明细" sheetId="1" r:id="rId1"/></sheets><calcPr calcMode="auto" fullCalcOnLoad="1"/></workbook>',
  )
  put('xl/styles.xml', style)
  put('xl/worksheets/sheet1.xml', sheet)
  const data = await packed(zip)
  const check = await openPackage(data, 'xlsx')
  const verify = await part(check, 'xl/worksheets/sheet1.xml')
  const matched = tags(verify, X, 'row')
  if (
    matched.length !== grid.length ||
    tags(verify, X, 'f').length !== (plan.formula === 'values' ? 0 : formulas)
  )
    throw Error('行数或公式复核失败')
  for (const [i, row] of matched.entries()) {
    const cells = children(row, X, 'c')
    const expected = grid[i]!
    if (cells.length !== expected.filter(Boolean).length) throw Error('列数复核失败')
    for (const c of cells) {
      const v = cellValue(c, [], [undefined, ...styles])
      const orig = expected[index(c.getAttribute('r')!.replace(/\d+$/, '')) - 1]
      if (!orig || v.value !== orig.value || v.formula !== orig.formula)
        throw Error('输出内容复核失败')
    }
  }
  const totals = fields.flatMap((label, index) => {
    if (!/金额|价税|合计|小计|销售额|收入|支出|amount|total/i.test(label)) return []
    const values = grid
      .slice(1)
      .map((r) => r[index])
      .filter((c) => c?.t === 'n' && c.value !== '')
    const uncertain = grid.slice(1).some((row) => row[index]?.formula && !row[index]?.hasCache)
    if (uncertain) return [label + '需重算']
    if (!values.length) return []
    const number = values.reduce((sum, c) => sum + Number(c!.value), 0)
    if (!Number.isFinite(number)) return [label + '需核对原表']
    return [
      label + ' ' + number.toFixed(2) + (values.some((c) => !!c?.formula) ? '（缓存值）' : ''),
    ]
  })
  return {
    data,
    name,
    note: [
      rows.length + ' 行 · ' + fields.length + ' 列',
      ...(formulas
        ? [formulas + ' 个公式' + (plan.formula === 'values' ? '已转缓存值' : '已保留')]
        : []),
      ...totals.slice(0, 4),
      '回读通过',
    ].join(' · '),
    preview: grid
      .slice(0, 6)
      .map((row) =>
        row.slice(0, 9).map((c) => (c?.formula ? '=' + c.formula : (c?.value ?? '')).slice(0, 72)),
      ),
  }
}

export async function spreadsheets(inputs: Input[], plan: Plan): Promise<Result[]> {
  const fields = new Set<string>(),
    rows: Row[] = [],
    calendar = new Set<boolean>()
  for (const input of inputs) await collect(input, plan, rows, fields, calendar)
  if (!rows.length) throw Error('没有可处理的明细行，请检查表头')
  if (rows.length * fields.size > 1500000) throw Error('数据区域超过单次上限，请分批处理')
  const headers = [...fields],
    date1904 = calendar.has(true)
  if (plan.mode === 'merge')
    return [await outputFile(rows, headers, plan, date1904, '汇总明细.xlsx')]
  const by = plan.group?.trim() || ''
  if (!fields.has(by)) throw Error('请选择拆分列。可用列名为 ' + headers.slice(0, 20).join('、'))
  if (inputs.length !== 1) throw Error('一次只拆分一份工作簿')
  const groups = new Map<string, Row[]>()
  for (const r of rows) {
    const c = r.cells.get(by)
    if (c?.formula !== undefined && !c.hasCache) throw Error('分组列需先重算并保存')
    const value = String(c?.value ?? '').trim()
    if (!groups.has(value)) groups.set(value, [])
    groups.get(value)!.push(r)
  }
  if (groups.size > 150) throw Error('分组超过 150 个，请检查拆分依据或缩小范围')
  const result: Result[] = []
  for (const [v, items] of groups) {
    const prefix = String(result.length + 1).padStart(3, '0') + '-'
    result.push(await outputFile(items, headers, plan, date1904, prefix + cleanName(v) + '.xlsx'))
  }
  if (
    result.length !== groups.size ||
    [...groups.values()].reduce((n, a) => n + a.length, 0) !== rows.length
  )
    throw Error('分组核对失败')
  return result
}

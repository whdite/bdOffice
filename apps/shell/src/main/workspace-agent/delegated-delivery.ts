import { readFile } from 'node:fs/promises'
import { join, resolve, relative } from 'node:path'
import { parseDocx } from '@genoffice/docx-engine'
import { readBasicWorkbook } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import { digest, type OfficeSubmit } from '@bigdogoffice/office-coordinator/protocol'
import type { TaskTargetVersion } from '../../shared/assistant-task-api'
import { ArtifactStore } from '@bigdogoffice/office-coordinator/artifacts'
import type { DelegatedScope } from './delegated-scope'

export function delegatedSave(
  root: string,
  name: string,
  receipts: readonly { path: string; saved?: TaskTargetVersion }[],
) {
  const path = resolve(root, name)
  const witness = receipts.find((r) => !relative(path, resolve(root, r.path)))?.saved
  return witness?.diskDigest && witness.complete && !witness.dirty ? witness : undefined
}

export interface TableCheck {
  source: string
  output: string
  table: number
  prices?: string
}
const digit = (s: string): number => {
  if (/^\d+$/.test(s)) return Number(s)
  const numbers = '零一二三四五六七八九'
  const parts = s.replace('两', '二').split('十')
  return parts.length === 1
    ? numbers.indexOf(parts[0])
    : (parts[0] ? numbers.indexOf(parts[0]) : 1) * 10 + (parts[1] ? numbers.indexOf(parts[1]) : 0)
}
/** The original user's positive scope constraint survives model paraphrasing. */
export function delegatedTableChecks(request: OfficeSubmit, aliases: string[]): TableCheck[] {
  const brief = request.brief ?? request.plan.goal
  const constraint = [
    ...brief.matchAll(
      /(?:只|仅)(?:改|修改|更新|调整|编辑)(?:动)?(?:第)?\s*([0-9一二两三四五六七八九十]+)\s*[张个]?表|\bonly (?:edit |update |change )?(?:the )?(first|second|third|\d+)(?:st|nd|rd|th)? table\b|(?:更新|修改|编辑|改)(?:全部|所有)(?:的)?表|\b(?:update|edit|change) all (?:the )?tables\b/giu,
    ),
  ].at(-1)
  const ordinal = constraint?.[2]?.toLowerCase()
  const table = constraint?.[1]
    ? digit(constraint[1])
    : ordinal
      ? ({ first: 1, second: 2, third: 3 }[ordinal] ?? Number(ordinal))
      : 0
  if (
    constraint &&
    /(?:不再|不用|不要|不用再|不必|do not|no longer)\s*$/iu.test(brief.slice(0, constraint.index))
  )
    return []
  if (!Number.isSafeInteger(table) || table < 1) return []
  const sources = request.inputs.map((f, i) => ({
    name: f.name,
    hash: f.sha256,
    alias: aliases[i],
  }))
  const xlsx = sources.filter((f) => /\.xlsx$/iu.test(f.name))
  const changesPrices =
    /(?:按|根据|参照|依据).{0,16}(?:价目表|价格清单|新价格|价表).{0,20}(?:更新|调整|改|替换)|(?:更新|修改|调整).{0,20}(?:单价|价格)|\bupdate\b.{0,30}\bprices?\b/iu.test(
      brief,
    ) && !/不(?:要|得)?(?:更改|修改|调整|改动|改).{0,5}(?:单价|价格)/u.test(brief)
  return request.plan.outputs
    .filter((n) => /\.docx$/iu.test(n))
    .flatMap((output) => {
      const docs = sources.filter((f) => /\.docx$/iu.test(f.name))
      const source =
        sources.find(
          (f) =>
            f.name === request.plan.templates?.[output] ||
            f.hash === request.plan.templates?.[output],
        ) ?? (docs.length === 1 ? docs[0] : undefined)
      return source
        ? [
            {
              source: source.alias,
              output,
              table,
              ...(changesPrices && xlsx.length === 1 ? { prices: xlsx[0].alias } : {}),
            },
          ]
        : []
    })
}
const sku = /^(?:sku|编码|编号|货号|物料编码|商品编码|产品编号|item(?: code)?|product id)$/iu
const price = /^(?:单价|价格|现价|含税单价|新单价|新价格|price|unit price)(?:[（(].*[)）])?$/iu
const value = (v: string) => {
  const n = v.trim().replace(/[,，]/gu, '')
  return /^-?\d+(?:\.\d+)?$/u.test(n) ? Number(n) : v.trim()
}
async function priceMap(path: string, wordRows: string[][]) {
  const book = await readBasicWorkbook(await readFile(path))
  const candidates: Map<string, string>[] = []
  for (const sheet of book.snapshot.sheets) {
    const rows = new Map<number, Map<string, string>>()
    for (const [address, cell] of Object.entries(sheet.cells)) {
      const m = /^([A-Z]+)(\d+)$/u.exec(address)
      if (!m || cell.value == null) continue
      const row = rows.get(Number(m[2])) ?? new Map<string, string>()
      row.set(m[1], String(cell.value).trim())
      rows.set(Number(m[2]), row)
    }
    let foundHeader = false
    for (const [number, header] of rows) {
      const ids = [...header].filter(([, v]) => sku.test(v)),
        prices = [...header].filter(([, v]) => price.test(v))
      if (ids.length !== 1 || prices.length !== 1) continue
      foundHeader = true
      const values = new Map<string, string>()
      for (const [n, row] of rows) {
        if (n <= number) continue
        const key = row.get(ids[0][0]),
          amount = row.get(prices[0][0])
        if (!key || amount === undefined) continue
        if (values.has(key) && value(values.get(key)!) !== value(amount))
          throw Error('工作表中同一 SKU 有多个价格。')
        values.set(key, amount)
      }
      if (values.size) candidates.push(values)
    }
    if (!foundHeader) {
      // A headerless two-column price list can still be verified against explicit document keys.
      const words = new Set(wordRows.flat().filter((s) => s && typeof value(s) !== 'number'))
      const related = new Map<string, string>()
      for (const row of rows.values()) {
        const entries = [...row.values()],
          keys = entries.filter((v) => words.has(v)),
          amounts = entries.filter((v) => typeof value(v) === 'number')
        if (entries.length !== 2 || keys.length !== 1 || amounts.length !== 1) continue
        if (related.has(keys[0]) && value(related.get(keys[0])!) !== value(amounts[0]))
          throw Error('工作表中同一 SKU 有多个价格。')
        related.set(keys[0], amounts[0])
      }
      if (related.size) candidates.push(related)
    }
  }
  if (candidates.length !== 1) throw Error('需要定位唯一的 SKU 与价格列。')
  return candidates[0]
}

export async function verifyDelegatedDelivery(
  root: string,
  scope: DelegatedScope,
  requiresSave: boolean,
  receipts: readonly { path: string; saved?: TaskTargetVersion }[],
): Promise<string[]> {
  const issues: string[] = [],
    frozen = new Map<string, string>(),
    missing = new Set<string>()
  const blobs = scope.artifactHome
    ? new ArtifactStore(join(scope.artifactHome, 'artifacts'))
    : undefined
  if (requiresSave)
    for (const name of scope.outputs) {
      const witness = delegatedSave(root, name, receipts)
      if (!witness?.diskDigest) {
        missing.add(name)
        issues.push('请完成「' + name + '」并取得本轮保存回执。其余已保存的终稿可沿用。')
      } else if (blobs) {
        try {
          frozen.set(
            name,
            (await blobs.savedVersion(scope.bindingId, root, name, witness.diskDigest)).path,
          )
        } catch {
          missing.add(name)
          issues.push('请重新核对并保存「' + name + '」，它的文件内容与本轮回执尚未匹配。')
        }
      }
    }
  const checks = (scope.tableChecks ?? []).filter((c) => !missing.has(c.output))
  return [...issues, ...(await verifyDelegatedTables(root, checks, frozen))]
}

export async function verifyDelegatedTables(
  root: string,
  checks: TableCheck[],
  frozen: ReadonlyMap<string, string> = new Map(),
): Promise<string[]> {
  const issues: string[] = []
  for (const check of checks) {
    try {
      const [before, after] = await Promise.all(
        [join(root, check.source), frozen.get(check.output) ?? join(root, check.output)].map(
          async (p) => parseDocx(await readFile(p)),
        ),
      )
      const beforeTables = before.blocks.filter((b) => b.type === 'table'),
        afterTables = after.blocks.filter((b) => b.type === 'table')
      const target = afterTables[check.table - 1],
        original = beforeTables[check.table - 1]
      if (!target?.table || !original?.table || beforeTables.length !== afterTables.length) {
        issues.push(check.output + '：核对目标表编号和表格数量。')
        continue
      }
      const rest = (b: typeof before, skip: typeof target) =>
        b.blocks.map((block) =>
          block === skip
            ? 'target'
            : {
                type: block.type,
                format: block.format,
                style: block.styleId,
                runs: block.runs,
                table: block.table,
                level: block.level,
              },
        )
      const parts = (doc: typeof before) => [
        doc.headerText,
        doc.headerParas,
        doc.headerImages,
        doc.footerText,
        doc.footerParas,
        doc.footerImages,
        doc.headerFirst,
        doc.footerFirst,
        doc.headerEven,
        doc.footerEven,
        doc.hfParts,
        doc.watermarkText,
      ]
      if (
        digest(rest(before, original)) !== digest(rest(after, target)) ||
        digest([...before.styles]) !== digest([...after.styles]) ||
        digest(parts(before)) !== digest(parts(after))
      )
        issues.push(check.output + '：目标表以外的内容或样式发生变化，请恢复后保存。')
      if (!check.prices) continue
      const rows = target.table.rows.map((row) => row.map((c) => c.paras.join(' ').trim()))
      const amounts = await priceMap(join(root, check.prices), rows)
      const header = rows.find((r) => r.some((s) => sku.test(s)) && r.some((s) => price.test(s)))
      let matches = 0
      for (const row of rows) {
        if (row === header) continue
        const keys = header
          ? [header.findIndex((v) => sku.test(v))]
          : row.flatMap((v, i) => (amounts.has(v) ? [i] : []))
        if (keys.length !== 1) continue
        const key = row[keys[0]],
          expected = amounts.get(key)
        const columns = header
          ? [header.findIndex((v) => price.test(v))]
          : row.flatMap((v, i) => (i !== keys[0] && typeof value(v) === 'number' ? [i] : []))
        if (expected === undefined || columns.length !== 1) {
          issues.push('请定位 ' + key + ' 的唯一来源价格和目标列。')
          continue
        }
        matches++
        if (value(row[columns[0]] ?? '') !== value(expected))
          issues.push(check.output + '：' + key + ' 应为 ' + expected + '，请修正、保存并回读。')
      }
      if (!matches) issues.push(check.output + '：目标表未能匹配价目表中的 SKU。')
    } catch (e) {
      issues.push(check.output + '：' + (e instanceof Error ? e.message : '无法读取已保存文件。'))
    }
  }
  return issues
}

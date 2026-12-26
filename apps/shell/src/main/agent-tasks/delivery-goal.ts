import { basename } from 'node:path'
import type { AgentToolCall } from '@genoffice/agent-core'
import { conversationRequest } from '@genoffice/agent-core'

type Format = 'docx' | 'xlsx' | 'pptx' | 'pdf' | 'md' | 'html'
interface CellGoal {
  address: string
  value: number
  sheet?: string
  file?: string
}
export interface DeliveryGoal {
  outputs: Format[]
  folder?: string
  minimum?: Partial<Record<Format, number>>
  edit?: Format
  slides?: number
  cell?: CellGoal
  noSave?: boolean
}
const types: [Format, RegExp][] = [
  ['docx', /word\b|docx\b|可编辑(?:的)?文档|文档文件/i],
  ['xlsx', /\bexcel\b|xlsx\b|xlsm\b|工作簿|电子表格/i],
  ['pptx', /pptx?\b|powerpoint\b|演示文稿|幻灯片/i],
  ['pdf', /pdf\b/i],
  ['md', /markdown\b|\.md\b/i],
  ['html', /html?\b/i],
]
const fileKind = (s: string) => types.find(([, re]) => re.test(s))?.[0]
const cn = '零一二三四五六七八九'
function count(s: string) {
  if (/^\d+$/.test(s)) return Number(s)
  const [t, u] = s.replace('两', '二').split('十')
  return u === undefined ? cn.indexOf(t!) : (t ? cn.indexOf(t) : 1) * 10 + (u ? cn.indexOf(u) : 0)
}
const make =
  /(?:转成|转换为|转为|生成|制作|创建|新建|另建|导出(?:为|成)?|保存为|另存为|整理成|输出|做(?:一份|个|一套|[一二三四五六七八九十两\d]+页)|写(?:一份|一个|一篇)|\b(?:create|generate|produce|export|make|write)\b)/iu
const explicitEdit =
  /(?:修改|改成|改为|写成|写入|填入|调整|更新|替换|加粗|润色|在原表|编辑(?:一下|这)|\b(?:edit|change|update|replace|set)\b)/iu
const onlyTalk =
  /(?:如何|怎么|为什么|是否|讲解|教我|给我步骤|只(?:需|要)?(?:在对话|在聊天|给出?思路|回答|讨论)|不要(?:修改|生成|创建|写入|操作)|先别(?:改|写|生成)|无需(?:文件|生成)|不用生成|(?:how (?:can|do|to)|why |do not (?:edit|create|generate)))/iu
const noSave =
  /(?:不要|不必|不用|暂不|先别|无需|禁止|别)(?:自动|直接|再)?(?:保存|另存|存盘)(?!原|源)|\b(?:do not|don't|without|never) sav/i

/** Only use explicit user clauses. File text, memory and tool arguments cannot broaden a goal. */
export function deliveryGoal(instruction: string): DeliveryGoal {
  const s = conversationRequest(instruction).normalize('NFKC')
  const empty: DeliveryGoal = { outputs: [] }
  const unsaved = noSave.test(s)
  if (unsaved) empty.noSave = true
  if (!s || onlyTalk.test(s)) return empty
  const formats = new Set<Format>()
  const goal: DeliveryGoal = { ...empty }
  const clauses = s.split(/[，,。；;\n]/)
  for (const clause of clauses) {
    const verb = make.exec(clause)
    const dest =
      /(?:放在|放入|交付到|交到|存到|存入|放到|交付目录|deliverables?|outputs?\b)/iu.test(clause)
    if (!verb && !dest && !/(?:包含|分别提供|交付|需要|我要).*(?:ppt|excel|word|pdf)/i.test(clause))
      continue
    if (/(?:不用|不要|不必|无需|不需要|不生成|不改动)/u.test(clause)) continue
    let part = verb ? clause.slice(verb.index) : clause
    // Drop named inputs before a conversion target, including "export Word to PDF".
    part = part.split(/(?:转为|转成|转换为|导出为|\b(?:to|as)\b)/i).at(-1)!
    if (!verb && !dest && !make.test(s)) continue
    for (const [format, re] of types) {
      const match = re.exec(part.split(/\bfrom\b|\bbased on\b|\busing\b/i)[0]!)
      if (!match) continue
      const tail = part.slice(match.index + match[0].length)
      if (
        /^(?:\s*(?:中的?|里的?|原件|来源|数据源|格式要求|文件中|素材|回函|内容|为依据|模板|表格中的?))/.test(
          tail,
        )
      )
        continue
      if (!verb && !dest && !/包含|分别提供|交付/.test(clause)) continue
      formats.add(format)
    }
  }
  const dest =
    /(?:放在|放入|放到|存入|保存到|交付到)(?:同一|指定的?)?[“"「]?([^，”"」。\n；]{1,100})/
      .exec(s)?.[1]
      ?.trim()
  if (
    dest &&
    /^(?:交付|成果|输出|deliverables?|outputs?)(?:目录|文件夹)?(?:[\\/][\w.-]+)*$/i.test(dest)
  )
    goal.folder = dest.replace(/(?:目录|文件夹)$/, '').replaceAll('\\', '/')
  // A brief can describe the artifacts before it gives their output location.
  if (goal.folder) {
    if (/(?:两份|一份|可编辑的?)\s*Word|Word\s*(?:文件|事实表)/i.test(s)) formats.add('docx')
    if (/(?:PDF\s*校样|导出.*PDF)/i.test(s)) formats.add('pdf')
    if (/(?:新(?:的)?|生成|另存|输出|复制并更新).*?\.xlsx\b/i.test(s)) formats.add('xlsx')
  }
  if (!unsaved && formats.has('pptx')) {
    const pages =
      /(?:^|[^\d第])([一二三四五六七八九十两零\d]{1,3})\s*[页张](?:的|可编辑|精美|\s){0,10}(?:pptx?|幻灯片|演示文稿|powerpoint)|(?:pptx?|演示文稿|powerpoint)[，,：:\s]*(?:共|需要|做成|包含)?\s*(\d+|[一二三四五六七八九十两]+)\s*(?:页|张|slides?)|(\d+)[ -]slides?\s+(?:presentation|deck|pptx?)/i.exec(
        s,
      )
    if (pages) {
      const n = count(pages[1] ?? pages[2] ?? pages[3]!)
      if (
        n > 0 &&
        !/(?:大约|约为|至少|至多|不少于|不超过|最多|左右|之内|以内|at least|up to|about|\d\s*[-~至]\s*\d)/i.test(
          s,
        )
      )
        goal.slides = n
    }
  }
  if (!unsaved) {
    goal.outputs = [...formats]
    const named = [...s.matchAll(/《([^》]+)\.(xlsx|docx|pptx|pdf)》/gi)]
    for (const format of formats) {
      const created = new Set(
        named
          .filter(
            (m) =>
              m[2]!.toLowerCase() === format &&
              /(?:新|复制|生成|创建|另存|输出|交付|导出)[^。,;]{0,24}$/.test(s.slice(0, m.index)),
          )
          .map((m) => m[1]),
      )
      if (created.size > 1) (goal.minimum ??= {})[format] = created.size
    }
    if (goal.folder && /两份(?:可编辑的?)?\s*Word/i.test(s)) (goal.minimum ??= {}).docx = 2
  }
  // A unique numeric assignment is machine-checkable. Never infer a target from a reference range.
  const raw = s
    .replace(/\$/g, '')
    .replace(/(?:保留|不要改动?|其他|不动)\s*[a-z]{1,3}\d{1,7}(?![a-z\d])/gi, '')
  const cells = [...raw.matchAll(/(?<![A-Za-z0-9_.])([A-Za-z]{1,3}[1-9]\d{0,6})(?![A-Za-z0-9_.])/g)]
  const target =
    /(?<![A-Za-z0-9_.:])([A-Za-z]{1,3}[1-9]\d{0,6})\s*(?:的值)?\s*(?:写成|写入|改为|改成|设为|设置为|填入|填成|更新为|=|\bto\b)\s*(-?\d+(?:\.\d+)?)(?=$|[。！,;、\s])/i.exec(
      raw,
    )
  if (
    target &&
    cells.length === 1 &&
    Number.isFinite(Number(target[2])) &&
    !formats.size &&
    /xlsx|xlsm|excel|工作表|单元格|表格|sheet|填入|写入|改为|写成/i.test(s)
  ) {
    const sheet =
      /(?:工作表|sheet)\s*[“"「']([^”"」']+)[”"」']|(?:^|[\s“"「'])([^!，；。"'「」“”\s]+)!\$?[A-Z]{1,3}\$?[1-9]/i.exec(
        s,
      )
    const file =
      /(?:[“"「《']([^”"」》'\\/]{1,130}\.xls[xm])[”"」》']|(?:打开|修改|更新|编辑|文件|[把将对在\s\\/])([^“”"'「」\s\\/，,。]{1,108}\.xls[xm])\b|^([A-Za-z0-9_.-]+\.xls[xm])\b)/i
        .exec(s)
        ?.slice(1)
        .find(Boolean)
    goal.cell = {
      address: target[1]!.toUpperCase(),
      value: Number(target[2]),
      ...(sheet ? { sheet: sheet[1] ?? sheet[2] } : {}),
      ...(file ? { file } : {}),
    }
    goal.edit = 'xlsx'
  } else if (!goal.outputs.length && explicitEdit.test(s) && !make.test(s)) {
    const kinds = types.filter(([, re]) => re.test(s))
    if (
      kinds.length === 1 &&
      /\.(?:docx|xlsx|xlsm|pptx|pdf|md|html?)\b|这份|当前|原表|本文档/i.test(s)
    )
      goal.edit = fileKind(s)
  }
  return goal
}
export function normalizedKind(type: string | undefined) {
  return type === 'xlsm' ? 'xlsx' : type === 'markdown' ? 'md' : type === 'htm' ? 'html' : type
}
export function conflict(goal: DeliveryGoal, call: AgentToolCall): string | undefined {
  const { name, input } = call
  if (
    goal.noSave &&
    /(?:^save_document$|\.save$|\.create$|^create_document$|^office\.export$)/.test(name)
  )
    return '用户要求暂不保存。保留当前草稿。'
  if (goal.slides && ['pptx.create', 'pptx.create_deck'].includes(name)) {
    const pages = input.slides ?? input.draftSlides ?? input.templatePages ?? input.pages
    if (Array.isArray(pages) && pages.length !== goal.slides)
      return (
        'Expected ' +
        goal.slides +
        ' slides, received ' +
        pages.length +
        '. Call pptx.create with all requested slides in one deck.'
      )
  }
  const cell = goal.cell
  if (!cell) return
  if (!['xlsx.edit', 'xlsx.set_formula', 'xlsx.write_range', 'office.edit'].includes(name)) return
  const range = String(input.range ?? input.address ?? '')
    .toUpperCase()
    .replaceAll('$', '')
  const values = input.values
  const scalar =
    Array.isArray(values) &&
    values.length === 1 &&
    Array.isArray(values[0]) &&
    values[0].length === 1
      ? values[0][0]
      : input.value
  const label = [cell.file, cell.sheet, cell.address].filter(Boolean).join(' / ')
  if (
    (cell.file && basename(String(input.path ?? '')).toLowerCase() !== cell.file.toLowerCase()) ||
    (cell.sheet && input.sheet !== cell.sheet) ||
    (range !== cell.address && range !== cell.address + ':' + cell.address) ||
    input.formula !== undefined ||
    scalar !== cell.value ||
    (values !== undefined &&
      (!Array.isArray(values) ||
        values.length !== 1 ||
        !Array.isArray(values[0]) ||
        values[0].length !== 1 ||
        values[0][0] !== cell.value))
  )
    return '用户指定 ' + label + ' = ' + cell.value + '。先读取目标，只修正该格。'
}

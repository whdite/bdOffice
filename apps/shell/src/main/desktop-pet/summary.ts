/** The pet gets one bounded, user-facing response. Never cut a sentence in half. */
export interface PetReply {
  kind: 'chat' | 'summary' | 'office'
  text: string
}
export const MAX_PET_REPLY = 240
const heading =
  /^(?:[一二三四五六七八九十\d]+[、.)]\s*)?(?:结论|核心结论|总结|摘要|要点|结果|主要发现|建议|进展|summary|bottom line|results?|answer|key findings?)(?:\s*[:：]\s*|$)/iu
const caution =
  /仍需|尚未|未能|没能|还需|未通过|无法|有误|风险|缺少|超出|不一致|待核对|失败|不能|不可|并未|未保存|cannot|missing|failed|unverified|still (?:need|pending)|blocked/iu
const preamble =
  /^(?:好的[，,。!！]?\s*$|(?:好[的呀]?[，,。]?\s*)?我(?:将|先|会先|打算|准备)|让我先|(?:i(?:'ll| will)|let me)\s)/iu
const intro =
  /(?:[:：]|(?:如下|以下(?:几|[一二三四五六七八九十\d]+)?(?:类|项|点|步|部分|种|组|个方面)|见下表|as follows|the following)[。.!！]?)\s*$/iu
const bullet =
  /^(?:[-*•+]\s+|\d{1,3}[.)、]\s*|[一二三四五六七八九十]{1,3}、\s*|[（(]\d{1,3}[）)]\s*)/u
const markup =
  /(?:\x60{3}|~~~|<\/?(?:think|thinking|analysis|tool_call|tool_result|reasoning)\b|(?:https?|file|data):\/\/|!\[|^\s*\|)/imu
const length = (text: string) => Array.from(text).length
const sentences = (text: string) =>
  text
    .split(/(?<=[。！？!?])|(?<=\.)\s+(?=[A-Z])/u)
    .map((s) => s.trim())
    .filter(Boolean)

function repeatsReceipt(sentence: string, names: readonly string[]) {
  if (!names.length) return false
  let rest = sentence
  for (const name of names) {
    const stem = name.replace(/\.[^.]+$/u, '')
    rest = rest.replaceAll(name, '')
    if (stem.length > 1) rest = rest.replaceAll(stem, '')
  }
  return !rest.replace(
    /(?:已经?|保存|生成|完成|文件|文档|成果|另存为|成功|核对|并|至|了|\b(?:saved|file|created|done|verified|successfully|and|the)\b|[\s。，、：:《》,.!！])/giu,
    '',
  )
}

function plainText(answer: string) {
  return answer
    .replace(
      /<(think|thinking|analysis|tool_call|tool_result|reasoning)\b[^>]*>[\s\S]*?(?:<\/\1>|$)/giu,
      '\n',
    )
    .replace(/(?:\x60{3}|~~~)[\s\S]*?(?:\x60{3}|~~~|$)/gu, '\n')
    .replace(/!\[[^\]\n]*\]\([^\n)]*\)/gu, '')
    .replace(/\[([^\]\n]+)\]\([^\n)]*\)/gu, '$1')
    .replace(/(?:https?|file|data):[^\s，。；）)]+/giu, '')
    .replace(/<[a-z/!][^<>\n]{0,120}>/giu, '')
    .replace(/(?:\*\*|~~|\x60)/gu, '')
    .replace(/__([^_\n]+)__/gu, '$1')
    .replace(/\r\n?/gu, '\n')
    .trim()
}

export function validatedPetSummary(value: unknown): string | undefined {
  if (typeof value !== 'string' || value.length > MAX_PET_REPLY * 2 || markup.test(value)) return
  const text = plainText(value)
  if (
    !text ||
    length(text) > MAX_PET_REPLY ||
    text.split('\n').length > 6 ||
    intro.test(text) ||
    preamble.test(text) ||
    (heading.test(text) && !text.replace(heading, ''))
  )
    return
  return text
}

function tableCategories(lines: string[]) {
  const cells = (line: string) =>
    line
      .replace(/^\||\|$/g, '')
      .split('|')
      .map((col) => col.trim())
  const names: string[] = []
  for (let i = 0; i + 1 < lines.length; i++) {
    const headers = cells(lines[i]!)
    if (headers.length < 2 || !cells(lines[i + 1]!).every((col) => /^:?-{2,}:?$/.test(col)))
      continue
    const column = headers.findIndex((h) =>
      /^(?:分类|类别|类型|文件夹|用途|分组|分类名称|category|type|group|folder)$/iu.test(h),
    )
    if (column < 0) continue
    for (i += 2; i < lines.length && lines[i]!.includes('|'); i++) {
      const label = cells(lines[i]!)[column]
      if (label && length(label) <= 32) names.push(label)
    }
  }
  return names
}

function compactList(items: string[], zh: boolean) {
  const separator = zh ? '、' : ', '
  const names = [...new Set(items.filter(Boolean))]
  if (!names.length) return ''
  const out: string[] = []
  for (const label of names) {
    if (out.length === 6 || length([...out, label].join(separator)) > 140) break
    out.push(label)
  }
  return (
    out.join(separator) +
    (out.length && out.length < names.length ? (zh ? ' 等' : ' and more') : '')
  )
}

function amounts(value: string) {
  return Array.from(value.matchAll(/[-−]?\d+(?:[.,]\d+)*\s*(?:美元|元|%|％)/gu), ([amount]) =>
    amount.replace(/\s+/g, '').replace('％', '%').replace('−', '-'),
  )
}

export function petReply(
  answer: string | undefined,
  saved: readonly string[] = [],
  suggested?: string,
  zh = true,
): PetReply | undefined {
  if (!answer?.trim()) return
  const text = plainText(answer)
  const lines = text.split('\n').map((line) => line.trim())
  const table = lines.some((line) => line.startsWith('|') || /^-{2,}\s*\|/u.test(line))
  const categories = table ? tableCategories(lines) : []
  const body: string[] = []
  const labels: string[] = []
  const choices = new Map<string, { score: number; order: number }>()
  let keyNext = false
  let warning = ''
  for (const raw of lines) {
    if (!raw) {
      if (body.at(-1)) body.push('')
      continue
    }
    if (/^(?:\||---|===|\{|\[\{)/u.test(raw) || (table && raw.includes('|'))) continue
    const marked = /^#{1,6}\s+/u.test(raw)
    const cleaned = raw.replace(/^(?:#{1,6}|>)\s*/u, '').trim()
    if (!cleaned) continue
    const item = cleaned.replace(bullet, '').trim()
    if (heading.test(item) && !item.replace(heading, '')) {
      keyNext = true
      continue
    }
    if (marked || bullet.test(cleaned)) {
      const label = item.split(/[:：]|\s+[—–-]\s+/u, 1)[0]!.trim()
      if (label && length(label) <= 38 && !intro.test(label) && !heading.test(label))
        labels.push(label)
    }
    const parts = sentences(item)
    const kept = parts.filter((s) => !repeatsReceipt(s, saved))
    if (!kept.length) continue
    body.push(kept.length === parts.length ? cleaned : kept.join(' '))
    for (const sentence of kept) {
      if (
        intro.test(sentence) ||
        preamble.test(sentence) ||
        choices.has(sentence) ||
        length(sentence) > MAX_PET_REPLY
      )
        continue
      const risk = caution.test(sentence)
      if (risk && !warning) warning = sentence
      if (marked && !risk && !heading.test(sentence)) continue
      const score =
        (risk ? 8 : 0) +
        (keyNext || heading.test(sentence) ? 6 : 0) +
        (/(?:已完成|已生成|已整理|已保存|共计|合计|建议|需你|\d[%％]|completed|saved)/iu.test(
          sentence,
        )
          ? 3
          : 0)
      choices.set(sentence, { score, order: choices.size })
      keyNext = false
    }
  }
  const direct = body.join('\n').trim()
  const offered = validatedPetSummary(suggested)
  const withWarning = (candidate: string) => {
    if (!warning || candidate.includes(warning) || caution.test(candidate)) return candidate
    const joined = candidate + '\n' + warning
    return length(joined) <= MAX_PET_REPLY ? joined : warning
  }
  // Do not turn a draft into a save receipt or repeat an outdated amount from a prior tool.
  const sourceAmounts = new Set(offered ? amounts(text) : [])
  const unsupportedClaim =
    offered &&
    ((!saved.length && /(?:已(?:经)?保存|保存成功|\bsaved\b)/iu.test(offered)) ||
      amounts(offered).some((amount) => !sourceAmounts.has(amount)))
  if (offered && !unsupportedClaim && !repeatsReceipt(offered, saved))
    return { kind: 'summary', text: withWarning(offered) }
  if (
    direct &&
    !table &&
    !markup.test(answer) &&
    !intro.test(direct) &&
    length(direct) <= MAX_PET_REPLY &&
    body.length <= 8
  ) {
    return { kind: 'chat', text: direct }
  }
  const list = compactList(categories.length ? categories : labels.length >= 2 ? labels : [], zh)
  const ranked = [...choices].sort((a, b) => b[1].score - a[1].score || a[1].order - b[1].order)
  if (list && !ranked.some(([line]) => heading.test(line))) {
    return { kind: 'summary', text: withWarning(list) }
  }
  const selected: typeof ranked = []
  let used = 0
  for (const entry of ranked) {
    const cost = length(entry[0]) + (used ? 1 : 0)
    if (used + cost > MAX_PET_REPLY) continue
    selected.push(entry)
    used += cost
    if (selected.length === 2) break
  }
  if (selected.length) {
    const excerpt = selected
      .sort((a, b) => a[1].order - b[1].order)
      .map(([sentence]) => sentence)
      .join(' ')
    return { kind: 'summary', text: excerpt }
  }
  if (!direct && saved.length) return
  if (!text && !/(?:\x60{3}|~~~)/u.test(answer)) return
  return {
    kind: 'office',
    text: zh ? '请在 Office 查看完整回复。' : 'Open the full reply in Office.',
  }
}

/** Plain-text callers consume only content, never the UI navigation hint. */
export function petSummary(answer: string | undefined, saved: readonly string[] = []) {
  const reply = petReply(answer, saved)
  return reply?.kind === 'office' ? undefined : reply?.text
}

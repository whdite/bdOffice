import { PDFDocument } from 'pdf-lib'
import { extname } from 'node:path'
import {
  part,
  openPackage,
  parts,
  instantiate,
  type Family,
  type Input,
  type Plan,
  type Result,
} from './package'
import { spreadsheets } from './spreadsheets'
import { formatWord } from './word'
import { restyleSlides } from './slides'

export type Run = { plan: Plan; inputs: Input[]; reference?: Input }
export function templateFamily(name: string): Family {
  const ext = extname(name).toLowerCase()
  if (['.docx', '.dotx'].includes(ext)) return 'docx'
  if (['.xlsx', '.xltx'].includes(ext)) return 'xlsx'
  if (['.pptx', '.potx'].includes(ext)) return 'pptx'
  throw Error('不是支持的模板类型')
}
export async function runTools({ inputs, plan, reference }: Run): Promise<Result[]> {
  if (!inputs.length) throw Error('请选择输入文件')
  if (plan.mode === 'merge' || plan.mode === 'split') return spreadsheets(inputs, plan)
  if (plan.mode === 'print') {
    const combined = await PDFDocument.create()
    const preview = [['来源', '打印页码']]
    for (const input of inputs) {
      const pdf = await PDFDocument.load(input.data, { updateMetadata: false })
      if (!pdf.getPageCount()) throw Error(input.name + ' 是空 PDF')
      const start = combined.getPageCount() + 1
      for (const p of await combined.copyPages(pdf, pdf.getPageIndices())) combined.addPage(p)
      preview.push([input.name, start + '–' + combined.getPageCount()])
    }
    const data = await combined.save()
    const checked = await PDFDocument.load(data)
    if (checked.getPageCount() !== combined.getPageCount()) throw Error('合并后的页数不符')
    return [
      {
        name: '打印合订本.pdf',
        data,
        preview,
        note: inputs.length + ' 份文件 · ' + checked.getPageCount() + ' 页，保存后可打开打印窗口',
      },
    ]
  }
  const input = inputs[0]!
  if (plan.mode === 'word') return [await formatWord(input, plan, reference)]
  if (plan.mode === 'slides') return [await restyleSlides(input, plan, reference)]
  if (plan.mode === 'templates') return [await instantiate(input, templateFamily(input.name))]
  if (plan.mode === 'pdf' && input.name.toLowerCase().endsWith('.pdf')) {
    const doc = await PDFDocument.load(input.data, { updateMetadata: false })
    if (!doc.getPageCount()) throw Error('PDF 没有可用页面')
    return [{ ...input, note: '已验证 PDF · ' + doc.getPageCount() + ' 页' }]
  }
  const family = templateFamily(input.name)
  const doc = await part(await openPackage(input.data, family), parts[family])
  if (!doc.documentElement) throw Error('无法复核输出文件')
  return [{ ...input, note: '已回读 ' + family.toUpperCase() + ' 文件结构，保留原件' }]
}

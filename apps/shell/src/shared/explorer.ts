// Only these verbs and opaque custom IDs cross the Explorer command line.
// Paths, prompts, output preferences and provider credentials never become shell code.
export const EXPLORER_FLAG = '--bdo-explorer='
export const EXPLORER_CHANNELS = {
  settings: 'explorer:get',
  save: 'explorer:save',
  folder: 'explorer:choose-folder',
} as const

export const explorerFamilies = {
  word: ['docx', 'doc', 'odt', 'wps', 'dotx'],
  sheet: ['xlsx', 'csv', 'tsv', 'xls', 'xlsb', 'ods', 'et', 'xltx'],
  slides: ['pptx', 'ppt', 'odp', 'dps', 'potx'],
  pdf: ['pdf'],
  text: ['md', 'html'],
} as const
export type FileKind = keyof typeof explorerFamilies
export const allExtensions: string[] = Object.values(explorerFamilies).flat()
export const familyNames: Record<FileKind, [string, string]> = {
  word: ['Word', 'Word'],
  sheet: ['Excel', 'Excel'],
  slides: ['PPT', 'PPT'],
  pdf: ['PDF', 'PDF'],
  text: ['Markdown / HTML', 'Markdown / HTML'],
}
export type ExplorerCategory = 'new' | 'offline' | 'ai' | 'share'
export interface ExplorerAction {
  id: string
  group: ExplorerCategory
  zh: string
  en: string
  extensions: readonly string[]
  prompt?: string
  deliver?: boolean
}
export const newFormats = ['docx', 'xlsx', 'pptx'] as const
const pdfInputs = [
  'docx',
  'xlsx',
  'pptx',
  'md',
  'html',
  'csv',
  'xls',
  'et',
  'dps',
  'wps',
  'doc',
  'ppt',
]
const aiInputs = allExtensions.filter((s) => !['dotx', 'xltx', 'potx'].includes(s))
export const explorerActions: ExplorerAction[] = [
  { id: 'new-docx', group: 'new', zh: 'Word 文档', en: 'Word document', extensions: [] },
  { id: 'new-xlsx', group: 'new', zh: 'Excel 工作簿', en: 'Excel workbook', extensions: [] },
  {
    id: 'new-pptx',
    group: 'new',
    zh: 'PPT 演示文稿',
    en: 'PowerPoint presentation',
    extensions: [],
  },
  { id: 'pdf', group: 'offline', zh: '转为 PDF', en: 'Convert to PDF', extensions: pdfInputs },
  { id: 'to-docx', group: 'offline', zh: 'PDF 转 Word', en: 'PDF to Word', extensions: ['pdf'] },
  { id: 'to-xlsx', group: 'offline', zh: 'PDF 转 Excel', en: 'PDF to Excel', extensions: ['pdf'] },
  {
    id: 'to-pptx',
    group: 'offline',
    zh: 'PDF 转 PPT',
    en: 'PDF to PowerPoint',
    extensions: ['pdf'],
  },
  {
    id: 'import',
    group: 'offline',
    zh: '转换 WPS、ET、DPS 工作副本',
    en: 'Make editable Office copies',
    extensions: ['wps', 'et', 'dps'],
  },
  {
    id: 'print',
    group: 'offline',
    zh: '生成合订 PDF',
    en: 'Combine for printing',
    extensions: [...pdfInputs, 'pdf'],
  },
  {
    id: 'reference',
    group: 'offline',
    zh: '套用 Word 范文格式…',
    en: 'Match a Word sample…',
    extensions: explorerFamilies.word,
  },
  {
    id: 'profile',
    group: 'offline',
    zh: '按预设排版',
    en: 'Apply Word preset',
    extensions: explorerFamilies.word,
  },
  {
    id: 'merge',
    group: 'offline',
    zh: '按表头汇总',
    en: 'Consolidate by header',
    extensions: explorerFamilies.sheet.filter((e) => e !== 'xltx'),
  },
  {
    id: 'split',
    group: 'offline',
    zh: '按列拆分',
    en: 'Split by column',
    extensions: explorerFamilies.sheet.filter((e) => e !== 'xltx'),
  },
  {
    id: 'restyle',
    group: 'offline',
    zh: '整套演示美化',
    en: 'Restyle slides',
    extensions: explorerFamilies.slides,
  },
  {
    id: 'templates',
    group: 'offline',
    zh: '加入我的模板',
    en: 'Add to my templates',
    extensions: ['docx', 'dotx', 'xlsx', 'xltx', 'pptx', 'potx'],
  },
  {
    id: 'summary',
    group: 'ai',
    zh: 'AI 总结文档',
    en: 'AI summary',
    extensions: aiInputs,
    deliver: true,
  },
  {
    id: 'polish',
    group: 'ai',
    zh: 'AI 润色与排版',
    en: 'AI polish and format',
    extensions: ['docx', 'doc', 'odt', 'wps', 'md', 'html'],
    deliver: true,
  },
]
export const cloudAction: ExplorerAction = {
  id: 'upload',
  group: 'share',
  zh: '上传到云空间…',
  en: 'Upload to cloud…',
  extensions: aiInputs,
}
export interface ExplorerCustom {
  id: string
  enabled: boolean
  title: string
  prompt: string
  kind: FileKind | 'all'
  deliver: boolean
}
export interface ExplorerSettings {
  enabled: boolean
  actions: string[]
  destination: 'source' | 'default' | 'folder'
  folder: string
  profile: 'official' | 'academic' | 'contract'
  column: string
  custom: ExplorerCustom[]
}
export interface ExplorerState {
  settings: ExplorerSettings
  installed: boolean
  cloud: boolean
  error?: string
}
export const defaultExplorerSettings = (): ExplorerSettings => ({
  enabled: false,
  actions: explorerActions.map((a) => a.id),
  destination: 'source',
  folder: '',
  profile: 'official',
  column: '部门',
  custom: [],
})
export const maxShortcuts = 12
export const customPattern =
  /^user-[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/
export function actionsFor(settings: ExplorerSettings, cloud: boolean): ExplorerAction[] {
  if (!settings.enabled) return []
  const builtins = cloud ? [...explorerActions, cloudAction] : explorerActions
  const custom = settings.custom
    .filter((c) => c.enabled)
    .map((c): ExplorerAction => ({
      id: c.id,
      group: 'ai',
      zh: c.title,
      en: c.title,
      extensions:
        c.kind === 'all'
          ? aiInputs
          : aiInputs.filter((ext) =>
              (explorerFamilies[c.kind as FileKind] as readonly string[]).includes(ext),
            ),
      prompt: c.prompt,
      deliver: c.deliver,
    }))
  return [...builtins.filter((a) => settings.actions.includes(a.id)), ...custom]
}
export type ExplorerNoticeAction = 'open' | 'reveal' | 'session' | 'close' | 'cancel'
export interface ExplorerNotice {
  id: string
  title: string
  text: string
  state: 'working' | 'ready' | 'attention' | 'error'
  files: string[]
  session: boolean
  cancel: boolean
  zh: boolean
}
export interface ExplorerApi {
  get(): Promise<ExplorerState>
  chooseFolder(): Promise<string | null>
  save(settings: ExplorerSettings): Promise<ExplorerState>
}
export interface ExplorerPopup {
  subscribe(callback: (notices: ExplorerNotice[]) => void): () => void
  act(id: string, action: ExplorerNoticeAction, index?: number): void
}
declare global {
  interface Window {
    bigDogExplorer?: ExplorerApi
    bigDogExplorerNotice?: ExplorerPopup
  }
}

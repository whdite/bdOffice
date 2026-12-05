/**
 * The offline presentation catalogue. Visual identity and the reusable page
 * structure are separate data, so new styles can reuse all native page layouts.
 * This module is safe to import from editor renderers and the CLI.
 */
export const SLIDE_LAYOUTS = [
  {
    id: 'cover',
    pageType: 'cover',
    name: 'Cover',
    nameZh: '封面',
    minSections: 0,
    maxSections: 2,
    purpose: 'Title and optional subtitle or credit.',
  },
  {
    id: 'agenda',
    pageType: 'content',
    name: 'Agenda',
    nameZh: '议程目录',
    minSections: 2,
    maxSections: 4,
    purpose: 'A sequence of topics, each with a short heading and description.',
  },
  {
    id: 'section',
    pageType: 'content',
    name: 'Section divider',
    nameZh: '章节过渡',
    minSections: 0,
    maxSections: 1,
    purpose: 'Introduce the next part of a presentation.',
  },
  {
    id: 'explain',
    pageType: 'content',
    name: 'Explanation',
    nameZh: '内容解读',
    minSections: 1,
    maxSections: 4,
    purpose: 'Parallel explanations with concise headings and prose.',
  },
  {
    id: 'compare',
    pageType: 'content',
    name: 'Comparison',
    nameZh: '双栏对比',
    minSections: 2,
    maxSections: 2,
    purpose: 'Two alternatives or comparable observations.',
  },
  {
    id: 'steps',
    pageType: 'content',
    name: 'Process',
    nameZh: '流程步骤',
    minSections: 2,
    maxSections: 4,
    purpose: 'Ordered actions or stages.',
  },
  {
    id: 'timeline',
    pageType: 'content',
    name: 'Timeline',
    nameZh: '时间轴',
    minSections: 2,
    maxSections: 4,
    purpose: 'Dates or milestones as headings, with the corresponding action as text.',
  },
  {
    id: 'kpi',
    pageType: 'data',
    name: 'Key metrics',
    nameZh: '关键指标',
    minSections: 2,
    maxSections: 4,
    purpose: 'Real values with units as headings; metric definition, period or comparison as text.',
  },
  {
    id: 'case-study',
    pageType: 'content',
    name: 'Case study',
    nameZh: '案例分析',
    minSections: 2,
    maxSections: 3,
    purpose: 'Situation, action and result, or equivalent evidence.',
  },
  {
    id: 'quote',
    pageType: 'content',
    name: 'Key statement',
    nameZh: '重点陈述',
    minSections: 1,
    maxSections: 1,
    purpose: 'One key message or sourced quotation in text, attribution in heading.',
  },
  {
    id: 'practice',
    pageType: 'content',
    name: 'Practice',
    nameZh: '练习任务',
    minSections: 1,
    maxSections: 4,
    purpose: 'A task followed by up to three short instructions.',
  },
  {
    id: 'photo',
    pageType: 'content',
    name: 'Photo and commentary',
    nameZh: '图文叙事',
    minSections: 1,
    maxSections: 2,
    purpose: 'One supplied image plus commentary; requires an available image URL.',
  },
  {
    id: 'summary',
    pageType: 'closing',
    name: 'Summary',
    nameZh: '结论摘要',
    minSections: 1,
    maxSections: 4,
    purpose: 'Concise takeaways or commitments.',
  },
  {
    id: 'closing',
    pageType: 'closing',
    name: 'Closing',
    nameZh: '收束行动',
    minSections: 0,
    maxSections: 2,
    purpose: 'Closing message and optional next action or contact.',
  },
] as const

export type SlideLayoutId = (typeof SLIDE_LAYOUTS)[number]['id']
export type SlideLayoutDefinition = (typeof SLIDE_LAYOUTS)[number]
export const SLIDE_LAYOUT_IDS = SLIDE_LAYOUTS.map(({ id }) => id)
// The workspace's semantic draft contract has no separate image-source list.
export const TEXT_SLIDE_LAYOUT_IDS = SLIDE_LAYOUT_IDS.filter((id) => id !== 'photo')

export function getSlideLayout(id: unknown): SlideLayoutDefinition | undefined {
  return SLIDE_LAYOUTS.find((layout) => layout.id === id)
}

export interface SlidePalette {
  paper: string
  ink: string
  body: string
  accent: string
  pale: string
  warm: string
  bright: string
}

export interface SlideTemplateDesign {
  name: string
  nameZh: string
  description: string
  keywords: readonly string[]
  preferredLayouts: readonly SlideLayoutId[]
  palette: SlidePalette
  font: string
  cover: 'split' | 'center' | 'editorial' | 'dark'
}

const templates = {
  report: {
    name: 'Management report',
    nameZh: '管理汇报',
    description: 'Clear progress, results, explanations and next actions.',
    keywords: ['report', 'business review', 'progress', '汇报', '工作报告', '周报', '总结'],
    preferredLayouts: [
      'cover',
      'agenda',
      'explain',
      'compare',
      'kpi',
      'timeline',
      'summary',
      'closing',
    ],
    palette: {
      paper: '#F8F7F3',
      ink: '#202E47',
      body: '#314157',
      accent: '#3B5683',
      pale: '#E6EBF3',
      warm: '#F4E8D7',
      bright: '#F0C784',
    },
    font: 'Microsoft YaHei',
    cover: 'split',
  },
  classroom: {
    name: 'Classroom lesson',
    nameZh: '课堂课件',
    description: 'Readable concepts, examples and focused student exercises.',
    keywords: [
      'lesson',
      'teaching',
      'classroom',
      'student',
      '教学',
      '课件',
      '课堂',
      '课程',
      '作业',
      '学生',
      '学习',
    ],
    preferredLayouts: [
      'cover',
      'agenda',
      'explain',
      'photo',
      'compare',
      'steps',
      'practice',
      'summary',
    ],
    palette: {
      paper: '#F7F8F2',
      ink: '#163D37',
      body: '#243C37',
      accent: '#176E5C',
      pale: '#E2EFE6',
      warm: '#F3E8D0',
      bright: '#ACE0BB',
    },
    font: 'Microsoft YaHei',
    cover: 'center',
  },
  consulting: {
    name: 'Decision and strategy',
    nameZh: '战略与方案',
    description: 'Evidence, alternatives, recommendation and a clear decision.',
    keywords: [
      'consulting',
      'strategy',
      'decision',
      'proposal',
      '咨询',
      '战略',
      '决策',
      '方案',
      '评审',
    ],
    preferredLayouts: [
      'cover',
      'agenda',
      'quote',
      'compare',
      'case-study',
      'kpi',
      'steps',
      'closing',
    ],
    palette: {
      paper: '#F7F8FA',
      ink: '#162C49',
      body: '#35465B',
      accent: '#245582',
      pale: '#E2EBF4',
      warm: '#F2EADF',
      bright: '#D4B77C',
    },
    font: 'Microsoft YaHei',
    cover: 'editorial',
  },
  finance: {
    name: 'Financial review',
    nameZh: '财务经营分析',
    description: 'Actual metrics, comparison periods, variances and drivers.',
    keywords: [
      'finance',
      'financial',
      'revenue',
      'budget',
      'profit',
      '财务',
      '经营',
      '营收',
      '预算',
      '利润',
      '损益',
    ],
    preferredLayouts: ['cover', 'kpi', 'compare', 'explain', 'timeline', 'case-study', 'summary'],
    palette: {
      paper: '#F4F7F7',
      ink: '#14383D',
      body: '#2D474D',
      accent: '#11666D',
      pale: '#DAEBEC',
      warm: '#F4ECD6',
      bright: '#E5BD72',
    },
    font: 'Microsoft YaHei',
    cover: 'dark',
  },
  research: {
    name: 'Academic research',
    nameZh: '学术科研',
    description: 'Question, method, findings, limitations and conclusions.',
    keywords: [
      'research',
      'academic',
      'paper',
      'thesis',
      'experiment',
      '科研',
      '学术',
      '论文',
      '答辩',
      '研究',
      '实验',
    ],
    preferredLayouts: [
      'cover',
      'section',
      'explain',
      'steps',
      'compare',
      'kpi',
      'photo',
      'summary',
    ],
    palette: {
      paper: '#FAFAF7',
      ink: '#27333B',
      body: '#414B54',
      accent: '#425A70',
      pale: '#E8EDF1',
      warm: '#F1E8D9',
      bright: '#C4D6E7',
    },
    font: 'Microsoft YaHei',
    cover: 'editorial',
  },
  product: {
    name: 'Product launch',
    nameZh: '产品发布',
    description: 'A strong product story, differentiators and visual demonstrations.',
    keywords: [
      'launch',
      'product',
      'technology',
      'demo',
      '产品发布',
      '发布会',
      '产品',
      '科技',
      '演示',
      '功能',
    ],
    preferredLayouts: ['cover', 'quote', 'photo', 'compare', 'steps', 'case-study', 'closing'],
    palette: {
      paper: '#F3F6FC',
      ink: '#172341',
      body: '#263A60',
      accent: '#304EAA',
      pale: '#E5EBFC',
      warm: '#EEE9F7',
      bright: '#96DAF2',
    },
    font: 'Microsoft YaHei',
    cover: 'dark',
  },
  project: {
    name: 'Project delivery',
    nameZh: '项目进度与交付',
    description: 'Milestones, status, risks and owned next steps.',
    keywords: [
      'project',
      'delivery',
      'milestone',
      'roadmap',
      '项目',
      '交付',
      '进度',
      '里程碑',
      '计划',
    ],
    preferredLayouts: [
      'cover',
      'agenda',
      'timeline',
      'steps',
      'kpi',
      'case-study',
      'summary',
      'closing',
    ],
    palette: {
      paper: '#F4F8F7',
      ink: '#203B3B',
      body: '#35504F',
      accent: '#287269',
      pale: '#E1EFEB',
      warm: '#F7EBDD',
      bright: '#B2DFCD',
    },
    font: 'Microsoft YaHei',
    cover: 'split',
  },
  'public-service': {
    name: 'Institutional briefing',
    nameZh: '机构与公共事务',
    description: 'Restrained official communication, policy context and commitments.',
    keywords: [
      'government',
      'institution',
      'policy',
      'public service',
      '政务',
      '政策',
      '机关',
      '公共事务',
      '机构',
    ],
    preferredLayouts: ['cover', 'agenda', 'section', 'explain', 'compare', 'timeline', 'summary'],
    palette: {
      paper: '#FAF8F5',
      ink: '#422829',
      body: '#493E3C',
      accent: '#8F3034',
      pale: '#F0E3E1',
      warm: '#F3E7D4',
      bright: '#EACB8F',
    },
    font: 'Microsoft YaHei',
    cover: 'editorial',
  },
  training: {
    name: 'Workshop and training',
    nameZh: '培训工作坊',
    description: 'Practical methods, examples, exercises and action checklists.',
    keywords: [
      'training',
      'workshop',
      'onboarding',
      'manual',
      '培训',
      '工作坊',
      '操作手册',
      '新员工',
      '实操',
    ],
    preferredLayouts: [
      'cover',
      'agenda',
      'section',
      'steps',
      'photo',
      'practice',
      'case-study',
      'closing',
    ],
    palette: {
      paper: '#F7F7F2',
      ink: '#3B3628',
      body: '#514A38',
      accent: '#836021',
      pale: '#F0EBD8',
      warm: '#E3ECE3',
      bright: '#F1CF82',
    },
    font: 'Microsoft YaHei',
    cover: 'center',
  },
  keynote: {
    name: 'Narrative keynote',
    nameZh: '主题演讲',
    description: 'Large messages, visual rhythm and memorable closing statements.',
    keywords: [
      'keynote',
      'speech',
      'conference',
      'storytelling',
      '主题演讲',
      '演讲',
      '大会',
      '故事',
    ],
    preferredLayouts: ['cover', 'quote', 'section', 'photo', 'case-study', 'closing'],
    palette: {
      paper: '#F8F5F0',
      ink: '#30262B',
      body: '#4A4044',
      accent: '#94505B',
      pale: '#F1E6E3',
      warm: '#EDE9D8',
      bright: '#F0C4A1',
    },
    font: 'Microsoft YaHei',
    cover: 'dark',
  },
  minimal: {
    name: 'Minimal editorial',
    nameZh: '极简编辑式',
    description: 'Typography-led pages, disciplined whitespace and restrained accents.',
    keywords: ['minimal', 'editorial', 'monochrome', 'clean', '极简', '黑白', '简洁', '编辑式'],
    preferredLayouts: ['cover', 'section', 'quote', 'explain', 'compare', 'photo', 'closing'],
    palette: {
      paper: '#FFFFFF',
      ink: '#242628',
      body: '#45484A',
      accent: '#555B60',
      pale: '#EBEDEF',
      warm: '#F3F0E9',
      bright: '#D9D8D3',
    },
    font: 'Microsoft YaHei',
    cover: 'editorial',
  },
  marketing: {
    name: 'Marketing and customer story',
    nameZh: '营销与客户案例',
    description: 'Audience needs, customer evidence, benefits and a concrete call to action.',
    keywords: [
      'marketing',
      'customer',
      'campaign',
      'sales',
      '营销',
      '客户',
      '市场推广',
      '销售',
      '案例',
    ],
    preferredLayouts: ['cover', 'photo', 'case-study', 'compare', 'kpi', 'quote', 'closing'],
    palette: {
      paper: '#FBF7F2',
      ink: '#392D46',
      body: '#50425C',
      accent: '#8D4F6E',
      pale: '#F1E4EC',
      warm: '#F4E8CF',
      bright: '#F6BA9D',
    },
    font: 'Microsoft YaHei',
    cover: 'split',
  },
} satisfies Record<string, SlideTemplateDesign>

export type SlideTemplateId = keyof typeof templates
export const SLIDE_TEMPLATE_IDS = Object.keys(templates) as SlideTemplateId[]
export const SLIDE_TEMPLATE_LIBRARY_VERSION = 1

export interface SlideTemplate extends SlideTemplateDesign {
  id: SlideTemplateId
}

export function getSlideTemplate(id: unknown): SlideTemplate | undefined {
  if (typeof id !== 'string' || !Object.prototype.hasOwnProperty.call(templates, id)) return
  const key = id as SlideTemplateId
  const template = templates[key]
  return {
    id: key,
    ...template,
    palette: { ...template.palette },
    keywords: [...template.keywords],
    preferredLayouts: [...template.preferredLayouts],
  }
}

function normalized(text: string): string {
  return text.normalize('NFKC').trim().toLowerCase()
}

export function searchSlideTemplates(
  query = '',
  layout?: string,
  limit = SLIDE_TEMPLATE_IDS.length,
) {
  const q = normalized(query)
  const terms = q.split(/[\s,，、;；。]+/).filter(Boolean)
  const scored = SLIDE_TEMPLATE_IDS.map((id, order) => {
    const template = getSlideTemplate(id)!
    const tags = [template.id, template.name, template.nameZh, ...template.keywords].map(normalized)
    const score = tags.reduce((sum, tag) => {
      if (!q) return sum
      if (q === tag) return sum + 12
      if (q.includes(tag)) return sum + Math.min(9, 3 + tag.length)
      return sum + (terms.some((term) => term.length > 1 && tag.includes(term)) ? 2 : 0)
    }, 0)
    const layoutScore = layout && template.preferredLayouts.some((id) => id === layout) ? 2 : 0
    return { template, order, score: score + layoutScore, matches: !q || score > 0 }
  })
  return scored
    .filter((row) => row.matches)
    .sort((a, b) => b.score - a.score || a.order - b.order)
    .slice(
      0,
      Math.max(
        1,
        Math.min(SLIDE_TEMPLATE_IDS.length, Math.floor(limit) || SLIDE_TEMPLATE_IDS.length),
      ),
    )
    .map(({ template }) => ({
      id: template.id,
      name: template.name,
      nameZh: template.nameZh,
      description: template.description,
      preferredLayouts: template.preferredLayouts,
    }))
}

export function selectSlideTemplate(brief: string): SlideTemplateId {
  return searchSlideTemplates(brief, undefined, 1)[0]?.id ?? 'report'
}

export function slideTemplateGuide(theme: SlideTemplateId): string {
  const template = getSlideTemplate(theme)!
  const p = template.palette
  return [
    template.description,
    'Use ' +
      template.font +
      ' for consistent typography. Content background ' +
      p.paper +
      ', heading ' +
      p.ink +
      ', body ' +
      p.body +
      ', accent ' +
      p.accent +
      ', secondary surfaces ' +
      p.pale +
      ' and ' +
      p.warm +
      ', contrast accent ' +
      p.bright +
      '.',
    'Prefer these page roles when they fit the brief: ' +
      template.preferredLayouts.join(', ') +
      '. Vary the composition across the deck.',
    'Fill the semantic slots with the actual evidence. Preserve explicit user colors, supplied master layouts and source identity. Use native chart/table operations for data-editable charts and tables, and detailed page specs for positioned drawings.',
  ].join('\n')
}

export function describeSlideTemplate(id: unknown) {
  const template = getSlideTemplate(id)
  if (!template) return
  return {
    source: 'builtin',
    libraryVersion: SLIDE_TEMPLATE_LIBRARY_VERSION,
    ...template,
    canvas: { width: 1280, height: 720 },
    styleGuide: slideTemplateGuide(template.id),
    layouts: SLIDE_LAYOUTS,
    workspaceLayouts: TEXT_SLIDE_LAYOUT_IDS,
    draftPage: {
      fields: ['layout', 'title', 'sections'],
      sectionFields: ['heading', 'text'],
      photoField: 'image (supplied image URL or path; supported by editor and CLI page resolution)',
      outline:
        'For a staged deck, use each layout id as the outline layout and pageType as its type.',
      example: { layout: 'cover', title: 'Presentation title', sections: [] },
    },
  }
}

export function slideDraftLayoutGuide(allowImages: boolean, role?: SlideLayoutId): string {
  return SLIDE_LAYOUTS.filter(
    (layout) => (allowImages || layout.id !== 'photo') && (!role || layout.id === role),
  )
    .map(
      (layout) =>
        layout.id +
        ' [' +
        layout.pageType +
        ']' +
        ' (' +
        layout.minSections +
        '–' +
        layout.maxSections +
        ' sections): ' +
        layout.purpose,
    )
    .join('\n')
}

export const SLIDE_TEMPLATE_SEARCH_FIELDS = {
  query: {
    type: 'string',
    description: 'Topic, audience, scenario or style keywords. Omit to browse all templates.',
  },
  layout: { type: 'string', enum: SLIDE_LAYOUT_IDS, description: 'Optional preferred page role.' },
  limit: {
    type: 'integer',
    minimum: 1,
    maximum: SLIDE_TEMPLATE_IDS.length,
    description: 'Maximum number of candidates.',
  },
}

export const SLIDE_TEMPLATE_GET_FIELDS = {
  id: { type: 'string', description: 'Exact template ID returned by the catalogue.' },
}

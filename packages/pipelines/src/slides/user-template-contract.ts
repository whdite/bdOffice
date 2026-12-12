export type UserTemplateRole = 'cover' | 'section' | 'content' | 'data' | 'closing'

export interface UserTemplateSlot {
  id: string
  kind: 'text' | 'image' | 'chart' | 'table'
  role?: 'title' | 'subtitle' | 'body'
  /** The content frame in native 96 dpi slide coordinates. */
  box: { x: number; y: number; w: number; h: number }
  /** A concise writing target. The final fit is measured by the PPT renderer. */
  suggestedCharacters?: number
}

export interface UserTemplateLayout {
  id: string
  name: string
  role: UserTemplateRole
  source: 'layout' | 'slide'
  fixedElements: number
  slots: UserTemplateSlot[]
}

export interface UserSlideTemplate {
  id: string
  name: string
  format: 'pptx' | 'potx'
  importedAt: string
  size: { cx: number; cy: number }
  canvas: { width: number; height: number }
  layouts: UserTemplateLayout[]
}

export interface UserTemplatePage {
  title: string
  brief?: string
  role?: UserTemplateRole
  layoutId?: string
  slots?: Record<string, unknown>
}

export interface UserTemplateVerification {
  templateId: string
  size: UserSlideTemplate['size']
  sha256: string
  pages: Array<{
    layoutId: string
    fixedElements: number
    textFrames: number
    fittedFrames: number
  }>
}

export function isUserSlideTemplateId(id: unknown): id is string {
  return typeof id === 'string' && /^user:[a-f0-9]{64}$/.test(id)
}

export const USER_TEMPLATE_PAGE_FIELDS = {
  title: { type: 'string', description: 'The slide title.' },
  brief: {
    type: 'string',
    description: 'Slide-ready content. The generator distributes paragraphs into body slots.',
  },
  role: { type: 'string', enum: ['cover', 'section', 'content', 'data', 'closing'] },
  layoutId: { type: 'string', description: 'Optional exact layout ID from the imported template.' },
  slots: {
    type: 'object',
    description:
      'Content keyed by template slot ID. Text accepts a string or paragraphs. Images use a URL, tables use {cells}, charts use {categories,series,kind}.',
  },
} as const

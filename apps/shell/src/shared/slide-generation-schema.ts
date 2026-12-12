import { SLIDE_TEMPLATE_IDS, TEXT_SLIDE_LAYOUT_IDS } from '@genoffice/pipelines/slides/draft-layout'
import { USER_TEMPLATE_PAGE_FIELDS } from '@genoffice/pipelines/slides/user-template-contract'

const color = { type: 'string', pattern: '^#?[0-9A-Fa-f]{6}$' }
const paragraphs = {
  type: 'array',
  minItems: 1,
  items: {
    type: 'object',
    properties: {
      runs: {
        type: 'array',
        minItems: 1,
        items: {
          type: 'object',
          properties: {
            text: { type: 'string', maxLength: 4000 },
            sizePt: { type: 'number', minimum: 6, maximum: 160 },
            bold: { type: 'boolean' },
            italic: { type: 'boolean' },
            color,
            font: { type: 'string' },
            lang: {
              type: 'string',
              description:
                'Optional language tag for native text wrapping, such as zh-CN or ja-JP.',
            },
          },
          required: ['text'],
        },
      },
      align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
    },
    required: ['runs'],
  },
}
/** Matches the structured 1280x720 page format consumed by the official generation pipeline. */
export const SLIDE_PAGE_SCHEMA = {
  type: 'object',
  properties: {
    background: color,
    elements: {
      type: 'array',
      minItems: 1,
      maxItems: 48,
      items: {
        type: 'object',
        properties: {
          type: { type: 'string', enum: ['text', 'shape', 'image', 'chart', 'table'] },
          x: { type: 'number' },
          y: { type: 'number' },
          w: { type: 'number', minimum: 1 },
          h: { type: 'number', minimum: 1 },
          paragraphs,
          shape: { type: 'string' },
          fill: color,
          url: { type: 'string' },
          valign: { type: 'string', enum: ['top', 'middle', 'bottom'] },
          kind: {
            type: 'string',
            description: 'Native chart kind returned by pptx.resolve_resource.',
          },
          categories: { type: 'array', items: { type: 'string' } },
          series: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                name: { type: 'string' },
                values: { type: 'array', items: { type: 'number' } },
              },
              required: ['name', 'values'],
            },
          },
          cells: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
        },
        required: ['type', 'x', 'y', 'w', 'h'],
        oneOf: [
          { properties: { type: { const: 'text' } }, required: ['paragraphs'] },
          { properties: { type: { const: 'shape' } }, required: ['shape'] },
          { properties: { type: { const: 'image' } }, required: ['url'] },
          { properties: { type: { const: 'chart' } }, required: ['kind', 'categories', 'series'] },
          { properties: { type: { const: 'table' } }, required: ['cells'] },
        ],
      },
    },
  },
  required: ['elements'],
}
const RESOURCE_PAGE_SCHEMA = {
  type: 'object',
  properties: {
    resourceId: {
      type: 'string',
      description: 'Exact concrete pm: resource page or component ID.',
    },
    slots: { type: 'object', description: 'Real values keyed by the source slot IDs.' },
    data: { type: 'object', description: 'Data for a chart/table component.' },
    box: { type: 'object', description: 'Optional component x,y,w,h in 1280x720 px.' },
  },
  required: ['resourceId'],
}
export const SLIDE_CREATE_FIELDS = {
  path: { type: 'string' },
  userTemplateId: {
    type: 'string',
    description: 'Exact My templates ID from pptx.list_user_templates. Use with templatePages.',
  },
  templatePages: {
    type: 'array',
    minItems: 1,
    maxItems: 50,
    items: { type: 'object', properties: USER_TEMPLATE_PAGE_FIELDS, required: ['title'] },
  },
  draftSlides: {
    type: 'array',
    minItems: 1,
    maxItems: 50,
    items: {
      type: 'object',
      properties: {
        layout: {
          type: 'string',
          enum: TEXT_SLIDE_LAYOUT_IDS,
          description: 'Use the semantic role and section limits returned by pptx.get_template.',
        },
        title: { type: 'string' },
        sections: {
          type: 'array',
          maxItems: 4,
          items: {
            type: 'object',
            properties: { heading: { type: 'string' }, text: { type: 'string' } },
          },
        },
      },
      required: ['layout', 'title', 'sections'],
    },
  },
  templateId: {
    type: 'string',
    enum: SLIDE_TEMPLATE_IDS,
    description:
      'Built-in template ID from pptx.search_templates and pptx.get_template; use with draftSlides.',
  },
  theme: {
    type: 'string',
    enum: SLIDE_TEMPLATE_IDS,
    description: 'Legacy alias of templateId for semantic drafts.',
  },
  slides: {
    type: 'array',
    minItems: 1,
    items: { oneOf: [SLIDE_PAGE_SCHEMA, RESOURCE_PAGE_SCHEMA] },
  },
  pages: {
    type: 'array',
    minItems: 1,
    items: { oneOf: [SLIDE_PAGE_SCHEMA, RESOURCE_PAGE_SCHEMA] },
  },
  spec: SLIDE_PAGE_SCHEMA,
  specJson: {
    type: 'string',
    description:
      'JSON encoding of a page spec with elements; every element needs type,x,y,w,h in pixels on a 1280x720 canvas. Text uses paragraphs:[{runs:[{text,color,sizePt}]}].',
  },
}

// Mirrors the official Workbook DSL format patch. Contract tests parse every field
// against workbookOperationSchema so upstream drift fails the merge gate.
const nullableBoolean = { type: ['boolean', 'null'] }
export const HEX_COLOR_SCHEMA = { type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' }
export const CELL_VALUE_SCHEMA = { type: ['string', 'number', 'boolean', 'null'] }
export const CELL_VALUES_SCHEMA = {
  type: 'array',
  minItems: 1,
  items: {
    type: 'array',
    minItems: 1,
    items: CELL_VALUE_SCHEMA,
  },
}
export const CHART_TYPES = ['column', 'bar', 'line', 'area', 'pie', 'doughnut']
export const CREATE_CHART_TYPES = [...CHART_TYPES, 'scatter']
export const CHART_TRENDLINES_SCHEMA = {
  type: 'object',
  description:
    'Scatter only. Zero-based series index -> list of native trendlines, e.g. {"0":[{"type":"linear","showEquation":true,"showRSquared":true}]}. Use [] to clear one series. Omit other series to preserve them.',
  minProperties: 1,
  maxProperties: 256,
  propertyNames: { pattern: '^(0|[1-9][0-9]{0,2})$' },
  additionalProperties: {
    type: 'array',
    maxItems: 12,
    items: {
      type: 'object',
      required: ['type'],
      additionalProperties: false,
      properties: {
        type: { type: 'string', enum: ['linear', 'log', 'exp', 'poly', 'power', 'movingAvg'] },
        order: { type: 'integer', minimum: 2, maximum: 6 },
        period: { type: 'integer', minimum: 2, maximum: 255 },
        showEquation: { type: 'boolean' },
        showRSquared: { type: 'boolean' },
        intercept: { type: 'number' },
        forward: { type: 'number', minimum: 0 },
        backward: { type: 'number', minimum: 0 },
      },
    },
  },
}

export const WORKBOOK_FORMAT_SCHEMA = {
  type: 'object',
  minProperties: 1,
  additionalProperties: false,
  properties: {
    bold: nullableBoolean,
    italic: nullableBoolean,
    underline: nullableBoolean,
    strikethrough: nullableBoolean,
    wrapText: nullableBoolean,
    fontFamily: { type: ['string', 'null'], minLength: 1, maxLength: 128 },
    fontSize: { type: ['number', 'null'], minimum: 1, maximum: 409 },
    fontColor: {
      ...HEX_COLOR_SCHEMA,
      type: ['string', 'null'],
      description: 'Text color, #RRGGBB. null clears the override.',
    },
    fillColor: {
      ...HEX_COLOR_SCHEMA,
      type: ['string', 'null'],
      description: 'Cell background color, #RRGGBB. This does not change text color.',
    },
    numberFormat: { type: ['string', 'null'], minLength: 1, maxLength: 255 },
    horizontalAlign: { enum: ['left', 'center', 'right', null] },
    verticalAlign: { enum: ['top', 'center', 'bottom', null] },
    textRotation: {
      anyOf: [{ type: 'integer', minimum: -90, maximum: 90 }, { enum: ['vertical', null] }],
    },
    indent: { type: ['integer', 'null'], minimum: 0, maximum: 250 },
    border: {
      type: 'object',
      additionalProperties: false,
      required: ['type'],
      properties: {
        type: { enum: ['all', 'top', 'bottom', 'left', 'right', 'none'] },
        color: HEX_COLOR_SCHEMA,
      },
    },
  },
}

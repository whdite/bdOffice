/** A supplied/named template or formatting standard takes precedence over defaults. */
export function hasOfficeTemplate(instruction: string): boolean {
  return (
    /(?:按(?:照)?|沿用|套用|遵循|依照|参照|复用|使用).{0,24}(?:指定|附件|原有|现有|上次|提供的|企业|公司|自定义|国标).{0,16}(?:模板|母版|版式|样式|格式|规范)|(?:附件|指定|提供的|原有|公司|企业)(?:的)?(?:模板|母版|样式|品牌规范)|品牌规范|国标格式/i.test(
      instruction,
    ) ||
    /\b(?:use|follow|reuse|match|apply)\s+(?:the\s+)?(?:attached|provided|existing|specified|company|brand|custom|previous)\s+(?:template|slide master|style guide|format|layout|standard)\b/i.test(
      instruction,
    )
  )
}

/** Generic requests for a polished layout still use the automatic defaults. */
export function hasExplicitOfficeFormatting(instruction: string): boolean {
  return (
    hasOfficeTemplate(instruction) ||
    /[大小一二三四五六七八初]号(?:字)?|宋体|黑体|楷体|仿宋|微软雅黑|[左右]对齐|居中|两端对齐|(?:字号|字体大小|行距|段[前后]|页边距|列宽|行高)\s*(?:为|是|设为|[:：])?\s*\d|(?:表头|背景|标题|主色|配色|色系).{0,8}(?:[红蓝绿紫橙白黑灰黄]色|#[\da-f]{3,8}|加粗)|\d\s*[:：]\s*\d+\s*(?:比例|画幅)/i.test(
      instruction,
    ) ||
    /(?:#(?:[\da-f]{8}|[\da-f]{6}|[\da-f]{3})\b|\b(?:Arial|Calibri|Times New Roman|Microsoft YaHei|Helvetica)\b|\b\d+(?:\.\d+)?\s*(?:pt|px|cm|mm|inches)\b|\b(?:16\s*:\s*9|4\s*:\s*3)\b|\b(?:left|right|center|centre)\s*align(?:ed|ment)?\b)/i.test(
      instruction,
    )
  )
}

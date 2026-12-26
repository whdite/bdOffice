/** Stable task reasons shared by chat, work records and local diagnostics.
 * Never return an upstream message, account identifier or credential. */
export function providerFailureReason(error: unknown) {
  try {
    const value = typeof error === 'object' && error ? (error as Record<string, unknown>) : {}
    const status = value.status ?? value.statusCode
    const code = typeof value.code === 'string' ? value.code.slice(0, 80) : ''
    const text = (
      typeof error === 'string' ? error : typeof value.message === 'string' ? value.message : ''
    ).slice(0, 1600)
    const detail = code + ' ' + text
    // Limit numeric matches to a status field or an HTTP error, not file names
    // such as 报价-401.docx or "read 429 cells".
    const http = Number(
      typeof status === 'number' || typeof status === 'string'
        ? status
        : /(?:^\s*|\bHTTP(?:\/[\d.]+)?\s*[:=]?\s*|\bstatus(?:\s+code)?\s*[:=]?\s*)(401|403|429)(?![\w.])/i.exec(
            text,
          )?.[1],
    )
    if (
      http === 401 ||
      /(?:invalid|incorrect|missing|expired|revoked)[ _-]?(?:api[ _-]?key|(?:access[ _-]?)?token)\b|invalid_grant|authentication[ _-]?(?:failed|error|required)|(?:session|token|credential|api[ _-]?key) (?:has )?(?:expired|is invalid)|\bunauthorized\b(?! (?:file|path|presentation|asset))|登录(?:已)?(?:失效|过期)|令牌(?:已)?(?:失效|过期)|认证失败|API\s*(?:密钥|Key).{0,8}(?:无效|过期|错误)/i.test(
        detail,
      )
    )
      return 'task_provider_auth_failed'
    if (http === 403 || /\bmodel[_ -]access[_ -]denied\b|无权使用(?:该|此)?模型/i.test(detail))
      return 'task_provider_forbidden'
    if (
      /insufficient[_ -](?:quota|balance)|(?:quota|credit)[_ -](?:exhausted|exceeded)|余额不足|额度(?:已)?(?:耗尽|用完)/i.test(
        detail,
      )
    )
      return 'task_provider_quota'
    if (http === 429 || /too many requests|rate[ _-]?limit|请求过于频繁|限流/i.test(detail))
      return 'task_provider_rate_limited'
    if (
      /AI (?:provider|model) is not configured|未配置(?:模型|\s*AI\s*服务商)|尚未配置\s*AI\s*(?:模型|服务商)/i.test(
        detail,
      )
    )
      return 'task_provider_not_configured'
    return undefined
  } catch {
    return undefined
  }
}

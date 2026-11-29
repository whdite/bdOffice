/** Local validation only. An invalid credential must never reach a transport or its logs. */
export const invalidApiKey = (value: string): boolean => /[^\x20-\x7e]/u.test(value.trim())
export const INVALID_API_KEY =
  'API Key 格式无效，请检查服务商的密钥设置。API keys must contain printable ASCII characters.'

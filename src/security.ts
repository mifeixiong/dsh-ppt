const SECRET_KEY = /(?:authorization|proxy-authorization|api[-_]?key|access[-_]?token|refresh[-_]?token|id[-_]?token|password|passwd|secret|cookie|set-cookie|private[-_]?key|client[-_]?secret|credential|session[-_]?token|auth[-_]?token|signature|x-api-key)/i
const PRIVATE_KEY_BLOCK = /-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----[\s\S]*?-----END [A-Z0-9 ]*PRIVATE KEY-----/g
const URL_CREDENTIALS = /(\b[a-z][a-z0-9+.-]*:\/\/)([^/\s:@]+):([^/\s@]+)@/gi
const AUTH_HEADER = /\b(proxy-authorization|authorization)\s*[:=]\s*(?:[A-Za-z]+\s+)?[^\s,;]+/gi
const HEADER_SECRET = /\b(x-api-key|api-key|apikey|x-auth-token|cookie|set-cookie)\s*[:=]\s*[^\s,;]+/gi
const AUTH_SCHEME = /\b(Bearer|Basic|Token|ApiKey)\s+[A-Za-z0-9._~+\/=-]+/gi
const JWT = /\beyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\b/g
const KEY_PREFIXES = /\b(?:sk|pk|rk)-(?:live-|test-|proj-|ant-)?[A-Za-z0-9_-]{16,}\b/g
const GITHUB_TOKEN = /\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,})\b/g
const SLACK_TOKEN = /\bxox[abprs]-[A-Za-z0-9-]{10,}\b/g
const AWS_KEY = /\b(?:AKIA|ASIA|AGPA|AIDA|AROA|AIPA|ANPA|ANVA)[0-9A-Z]{16}\b/g
const QUERY_SECRET = /([?&](?:api[_-]?key|access[_-]?token|refresh[_-]?token|id[_-]?token|token|key|secret|password|passwd|signature|sig|auth|client[_-]?secret|session[_-]?token|x-amz-signature|x-amz-credential|x-amz-security-token)=)[^&#\s]+/gi
const ASSIGNED_SECRET = /\b(api[_-]?key|access[_-]?token|refresh[_-]?token|id[_-]?token|token|secret|password|passwd|client[_-]?secret|private[_-]?key)\b["']?\s*[:=]\s*["']?[^\s,;"'&]+["']?/gi

export function redactText(value: string): string {
  return value
    .replace(PRIVATE_KEY_BLOCK, '[REDACTED]')
    .replace(URL_CREDENTIALS, '$1[REDACTED]@')
    .replace(AUTH_HEADER, '$1: [REDACTED]')
    .replace(HEADER_SECRET, '$1: [REDACTED]')
    .replace(AUTH_SCHEME, '$1 [REDACTED]')
    .replace(JWT, '[REDACTED]')
    .replace(KEY_PREFIXES, '[REDACTED]')
    .replace(GITHUB_TOKEN, '[REDACTED]')
    .replace(SLACK_TOKEN, '[REDACTED]')
    .replace(AWS_KEY, '[REDACTED]')
    .replace(QUERY_SECRET, '$1[REDACTED]')
    .replace(ASSIGNED_SECRET, '$1=[REDACTED]')
}

export function redactValue(value: unknown, seen = new WeakSet<object>()): unknown {
  if (typeof value === 'string') return redactText(value)
  if (value === null || typeof value !== 'object') return value
  if (seen.has(value)) return '[Circular]'
  seen.add(value)
  if (Array.isArray(value)) return value.map(item => redactValue(item, seen))
  const output: Record<string, unknown> = {}
  for (const [key, item] of Object.entries(value)) {
    output[key] = SECRET_KEY.test(key) ? '[REDACTED]' : redactValue(item, seen)
  }
  return output
}

export function safeErrorMessage(error: unknown, maxChars = 2_000): string {
  const raw = error instanceof Error ? error.message : String(error)
  const redacted = redactText(raw)
  return redacted.length <= maxChars ? redacted : `${redacted.slice(0, maxChars)}…`
}

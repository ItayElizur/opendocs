export type ErrorCategory = 'context' | 'rateLimit' | 'credits' | 'overloaded' | 'connect' | 'auth' | 'timeout' | 'cancelled' | 'empty' | 'model'

/** Sorts a failed turn's message (errorText's output) into an actionable category, or null when unrecognized. */
export function classifyError(raw: string): ErrorCategory | null {
  const t = raw.toLowerCase()
  const status = Number(/http (\d{3})/.exec(t)?.[1])
  if (t.includes('operation was aborted')) return 'cancelled'
  if (t.includes('timed out')) return 'timeout'
  if (t.includes('empty stream')) return 'empty'
  if (status === 404 || t.includes('not_found')) return 'model'
  if (status === 402 || /insufficient[_ ]quota|credits? (have been |are |is )?(exhausted|insufficient|too low)|(exhausted|insufficient) credit/.test(t)) return 'credits'
  if (status === 413 || /context[_ ]length|context window|prompt is too long|too many tokens|token count exceeds|maximum number of tokens/.test(t)) return 'context'
  if (status === 429 || t.includes('rate limit') || t.includes('resource_exhausted')) return 'rateLimit'
  if (/api key not valid|invalid x-api-key|incorrect api key/.test(t) || status === 401 || (status === 403 && !t.includes('web page'))) return 'auth'
  if ([500, 502, 503, 504, 529].includes(status) || t.includes('overloaded')) return 'overloaded'
  if (t.includes('fetch failed')) return 'connect'
  return null
}

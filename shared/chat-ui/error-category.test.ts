import { describe, expect, it } from 'vitest'
import { classifyError } from '@officeai/ai-provider'

const cases: Array<[string, string | null]> = [
  // Anthropic
  ['Claude HTTP 400: {"type":"error","error":{"type":"invalid_request_error","message":"prompt is too long: 250000 tokens > 200000 maximum"}}', 'context'],
  ['Claude HTTP 429: {"type":"error","error":{"type":"rate_limit_error","message":"Number of request tokens has exceeded your per-minute rate limit"}}', 'rateLimit'],
  ['Claude HTTP 529: {"type":"error","error":{"type":"overloaded_error","message":"Overloaded"}}', 'overloaded'],
  ['Claude HTTP 401: {"type":"error","error":{"type":"authentication_error","message":"invalid x-api-key"}}', 'auth'],
  ['Claude HTTP 400: {"error":{"message":"Your credit balance is too low (insufficient credits)"}}', 'credits'],
  // Gemini
  ['Gemini HTTP 400: {"error":{"code":400,"message":"The input token count exceeds the maximum number of tokens allowed 1048576.","status":"INVALID_ARGUMENT"}}', 'context'],
  ['Gemini HTTP 429: {"error":{"code":429,"message":"Quota exceeded","status":"RESOURCE_EXHAUSTED"}}', 'rateLimit'],
  ['Gemini HTTP 503: {"error":{"code":503,"message":"The model is overloaded.","status":"UNAVAILABLE"}}', 'overloaded'],
  ['Gemini HTTP 400: {"error":{"code":400,"message":"API key not valid. Please pass a valid API key.","status":"INVALID_ARGUMENT"}}', 'auth'],
  ['HTTP 404: [{ "error": { "code": 404, "message": "Publisher model `projects/1/locations/global/publishers/google/models/gemini-3.5-flashs` was not found or your project does not have access to it.", "status": "NOT_FOUND" } } ]', 'model'],
  ['Gemini HTTP 403: {"error":{"code":403,"message":"Permission denied"}}', 'auth'],
  // OpenAI-compatible
  ['HTTP 400: {"error":{"message":"This model\'s maximum context length is 128000 tokens.","code":"context_length_exceeded"}}', 'context'],
  ['HTTP 429: {"error":{"message":"You exceeded your current quota","type":"insufficient_quota"}}', 'credits'],
  ['HTTP 429: {"error":{"message":"Rate limit reached for requests"}}', 'rateLimit'],
  ['HTTP 500: {"error":{"message":"The server had an error"}}', 'overloaded'],
  // Gateway
  ['Your credits have been exhausted. Top up to continue.', 'credits'],
  ['HTTP 402: payment required', 'credits'],
  ['HTTP 413: request entity too large', 'context'],
  ['HTTP 502: bad gateway', 'overloaded'],
  ['HTTP 403: the service returned a web page instead of an API response (likely a temporary network or gateway block) — check your connection and retry', null],
  // Local
  ['The model fetch failed: getaddrinfo ENOTFOUND api.example.com', 'connect'],
  ['AI request timed out: no data received from the network for 60s', 'timeout'],
  ['This operation was aborted', 'cancelled'],
  ['Claude returned no content (empty stream)', 'empty'],
  ['Something unexpected', null],
]

describe('classifyError', () => {
  it.each(cases)('%s', (raw, expected) => expect(classifyError(raw)).toBe(expected))
})

import type { AiProviderId } from './types'

// The provider's own list of models (issue #212): the settings panel shows it in place of a built-in list.
// See models.ts.md for the endpoints, what is filtered and what is not verified.

export interface ListModelsRequest {
  provider: AiProviderId
  apiKey: string
  /** Custom only (the other providers have a fixed address). */
  baseUrl?: string | undefined
}

const OPENAI_STYLE_BASE_URLS: Partial<Record<AiProviderId, string>> = {
  deepseek: 'https://api.deepseek.com/v1',
  openai: 'https://api.openai.com/v1',
}

// How a chat model is told apart from the rest, best evidence first:
//   1. what the provider says about the model (Gemini's supportedGenerationMethods; a type, mode, output modality or chat
//      capability a gateway reports). Claude's and DeepSeek's lists hold chat models only, so they are not filtered.
//   2. only when a row says nothing: its name. A last resort, kept to families that cannot answer a chat message.
const NAME_NOT_CHAT = /embed|whisper|tts|dall-e|moderation|transcribe|speech|realtime|audio|image|codex|deep-research|computer-use|\blive\b|rerank/i

// Old completion-only OpenAI names (gpt-3.5-turbo-instruct, davinci, babbage). Only OpenAI: on a self-hosted server
// "-Instruct" is simply how most chat models are named (Qwen2.5-72B-Instruct, Llama-3.1-8B-Instruct).
const OPENAI_COMPLETION_ONLY = /instruct|davinci|babbage/i

type Row = Record<string, unknown>
const asRow = (v: unknown): Row | undefined => (v && typeof v === 'object' ? (v as Row) : undefined)
const NOT_CHAT_TYPES = /^(embedding|embeddings|embed|rerank|image|image_generation|audio|audio_speech|audio_transcription|speech|tts|moderation|moderations)$/i

/** What a row itself says: true (chat), false (not chat) or undefined (nothing to go on). */
function declaredChat(row: Row): boolean | undefined {
  // LiteLLM-style model info and LM Studio / vLLM-style type fields.
  for (const key of ['mode', 'type']) {
    const v = row[key]
    if (typeof v !== 'string') continue
    if (NOT_CHAT_TYPES.test(v)) return false
    if (/^(chat|llm|vlm|text|completion)$/i.test(v)) return true // an unrecognised value says nothing: the other fields are still read
  }
  // OpenRouter-style: what the model outputs.
  const arch = asRow(row['architecture'])
  const out = arch?.['output_modalities'] ?? asRow(row['modalities'])?.['output'] ?? row['output_modalities']
  if (Array.isArray(out) && out.length > 0) return out.includes('text')
  // Mistral-style capability flags.
  const cap = asRow(row['capabilities'])
  if (cap && typeof cap['completion_chat'] === 'boolean') return cap['completion_chat']
  return undefined
}

/** Pure: the ids a response holds, in the provider's order, chat models only, no duplicates. */
export function parseModelList(provider: AiProviderId, body: unknown): string[] {
  const obj = asRow(body) ?? {}
  const rows = Array.isArray(obj['data']) ? obj['data'] : Array.isArray(obj['models']) ? obj['models'] : []
  const ids: string[] = []
  for (const raw of rows) {
    const row = typeof raw === 'string' ? undefined : asRow(raw)
    let id: string | undefined
    let chat: boolean | undefined
    if (typeof raw === 'string') id = raw
    else if (row && provider === 'gemini') {
      // "models/gemini-x" is Gemini's name for the id the chat call wants. Only models that can generateContent chat.
      const methods = Array.isArray(row['supportedGenerationMethods']) ? row['supportedGenerationMethods'] : []
      if (!methods.includes('generateContent')) continue
      id = typeof row['name'] === 'string' ? row['name'].replace(/^models\//, '') : undefined
      chat = !NAME_NOT_CHAT.test(id ?? '') // tts, image and live models also say generateContent; only their names tell
    } else if (row) {
      id = typeof row['id'] === 'string' ? row['id'] : undefined
      if (provider === 'anthropic' || provider === 'deepseek') chat = true
      else chat = declaredChat(row) ?? (!NAME_NOT_CHAT.test(id ?? '') && !(provider === 'openai' && OPENAI_COMPLETION_ONLY.test(id ?? '')))
    }
    if (typeof raw === 'string') chat = !NAME_NOT_CHAT.test(raw)
    if (!id || !chat || ids.includes(id)) continue
    ids.push(id)
  }
  return ids
}

/** The words after "Could not load models:", short enough for one grey line. */
function describeFailure(status: number): string {
  if (status === 401 || status === 403) return `the key was rejected (HTTP ${status})`
  if (status === 404) return 'this address has no model list (HTTP 404)'
  return `the server answered HTTP ${status}`
}

const cache = new Map<string, string[]>()

/**
 * Asks the provider for its models. In-memory cache per provider, address and key until the page closes (nothing is
 * stored); `refresh` skips it. `fetchFn` is the page's fetch, so a TLS bypass the host applies counts here as in chat.
 */
export async function listModels(
  req: ListModelsRequest,
  opts: { refresh?: boolean; signal?: AbortSignal; fetchFn?: typeof globalThis.fetch } = {},
): Promise<string[]> {
  const base = req.provider === 'custom' ? (req.baseUrl ?? '').trim().replace(/\/+$/, '') : OPENAI_STYLE_BASE_URLS[req.provider]
  if (req.provider === 'custom' && !base) throw new Error('enter the Base URL first')
  const cacheKey = `${req.provider}\n${base ?? ''}\n${req.apiKey}`
  const hit = opts.refresh ? undefined : cache.get(cacheKey)
  if (hit) return hit

  const doFetch = opts.fetchFn ?? globalThis.fetch.bind(globalThis)
  const headers: Record<string, string> = {}
  let url: string
  if (req.provider === 'anthropic') {
    url = 'https://api.anthropic.com/v1/models?limit=1000'
    headers['x-api-key'] = req.apiKey
    headers['anthropic-version'] = '2023-06-01'
    headers['anthropic-dangerous-direct-browser-access'] = 'true' // same header chat sends, or the browser call is refused
  } else if (req.provider === 'gemini') {
    url = 'https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000'
    headers['x-goog-api-key'] = req.apiKey
  } else {
    url = `${base}/models`
    if (req.apiKey) headers['Authorization'] = `Bearer ${req.apiKey}`
  }

  const ids: string[] = []
  // Gemini pages its list; the others return everything at once. A few pages is more than any account has.
  for (let page = 0; page < 5; page++) {
    let res: Response
    try {
      res = await doFetch(url, { headers, ...(opts.signal ? { signal: opts.signal } : {}) })
    } catch (e) {
      if (opts.signal?.aborted) throw e
      throw new Error('the server could not be reached')
    }
    if (!res.ok) throw new Error(describeFailure(res.status))
    let body: unknown
    try {
      body = await res.json()
    } catch {
      throw new Error('the answer was not a model list')
    }
    for (const id of parseModelList(req.provider, body)) if (!ids.includes(id)) ids.push(id)
    const next = asRow(body)?.['nextPageToken']
    if (req.provider !== 'gemini' || typeof next !== 'string' || !next) break
    url = `https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000&pageToken=${encodeURIComponent(next)}`
  }
  if (ids.length === 0) throw new Error('the list was empty')
  cache.set(cacheKey, ids)
  return ids
}

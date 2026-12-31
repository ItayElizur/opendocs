import { beforeEach, describe, expect, it, vi } from 'vitest'
import { listModels, parseModelList } from '@officeai/ai-provider'

// Issue #212: the provider's own model list. Only the parsing, the filter and the request shape are checked here;
// that each live endpoint answers a browser request is not (see models.ts.md).

const ok = (body: unknown): Response => new Response(JSON.stringify(body), { status: 200 })

describe('parseModelList', () => {
  it('OpenAI style: ids in order, without embedding, speech or image models, no duplicates', () => {
    const body = { data: [{ id: 'gpt-4.1' }, { id: 'text-embedding-3-small' }, { id: 'whisper-1' }, { id: 'tts-1' }, { id: 'dall-e-3' }, { id: 'gpt-4.1' }, { id: 'gpt-4o-mini' }] }
    expect(parseModelList('openai', body)).toEqual(['gpt-4.1', 'gpt-4o-mini'])
  })
  it('Gemini: keeps only models that can generateContent and cuts the "models/" prefix', () => {
    const body = { models: [
      { name: 'models/gemini-2.5-flash', supportedGenerationMethods: ['generateContent', 'countTokens'] },
      { name: 'models/text-embedding-004', supportedGenerationMethods: ['embedContent'] },
      { name: 'models/aqa', supportedGenerationMethods: ['generateAnswer'] },
    ] }
    expect(parseModelList('gemini', body)).toEqual(['gemini-2.5-flash'])
  })
  it('a gateway that says what a model is wins over its name', () => {
    const body = { data: [
      { id: 'nomic-chat-image', architecture: { output_modalities: ['text'] } }, // the name looks like image, the row says text out
      { id: 'flux-schnell', architecture: { output_modalities: ['image'] } }, // the name says nothing, the row says image out
      { id: 'bge-m3', type: 'embeddings' },
      { id: 'qwen3', type: 'llm' },
      { id: 'mistral-embed-like', capabilities: { completion_chat: false } },
      { id: 'mistral-large', capabilities: { completion_chat: true } },
      { id: 'text-embedding-x', mode: 'embedding' },
    ] }
    expect(parseModelList('custom', body)).toEqual(['nomic-chat-image', 'qwen3', 'mistral-large'])
  })
  it('Claude and DeepSeek lists hold chat models only, so no name filter is applied to them', () => {
    expect(parseModelList('anthropic', { data: [{ id: 'claude-audio-x' }, { id: 'claude-haiku-5-5' }] })).toEqual(['claude-audio-x', 'claude-haiku-5-5'])
    expect(parseModelList('deepseek', { data: [{ id: 'deepseek-chat' }, { id: 'deepseek-reasoner' }] })).toEqual(['deepseek-chat', 'deepseek-reasoner'])
  })
  it('Gemini: a tts or image model that also says generateContent is still left out, by name (last resort)', () => {
    const gc = ['generateContent']
    const body = { models: [
      { name: 'models/gemini-3-flash', supportedGenerationMethods: gc },
      { name: 'models/gemini-3-flash-preview-tts', supportedGenerationMethods: gc },
      { name: 'models/gemini-3-flash-image', supportedGenerationMethods: gc },
    ] }
    expect(parseModelList('gemini', body)).toEqual(['gemini-3-flash'])
  })
  it('-Instruct is how self-hosted chat models are named, so only OpenAI loses its completion-only names', () => {
    const body = { data: [{ id: 'Qwen/Qwen2.5-72B-Instruct' }, { id: 'gpt-3.5-turbo-instruct' }, { id: 'davinci-002' }, { id: 'gpt-4.1' }] }
    expect(parseModelList('custom', body)).toEqual(['Qwen/Qwen2.5-72B-Instruct', 'gpt-3.5-turbo-instruct', 'davinci-002', 'gpt-4.1'])
    expect(parseModelList('openai', body)).toEqual(['gpt-4.1'])
  })
  it('an unrecognised mode or type does not stop the other fields being read', () => {
    expect(parseModelList('custom', { data: [{ id: 'flux-schnell', mode: 'other', architecture: { output_modalities: ['image'] } }] })).toEqual([])
  })
  it('accepts a bare list of strings and ignores junk', () => {
    expect(parseModelList('custom', { data: ['llama3.1:8b', 5, null, { x: 1 }] })).toEqual(['llama3.1:8b'])
    expect(parseModelList('custom', null)).toEqual([])
  })
})

describe('listModels', () => {
  beforeEach(() => vi.restoreAllMocks())

  it('Claude: asks api.anthropic.com with the key, the version and the browser header', async () => {
    const fetchFn = vi.fn(async () => ok({ data: [{ id: 'claude-opus-4-7' }] }))
    expect(await listModels({ provider: 'anthropic', apiKey: 'k-anth' }, { fetchFn })).toEqual(['claude-opus-4-7'])
    const [url, init] = fetchFn.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toContain('https://api.anthropic.com/v1/models')
    expect(init.headers).toMatchObject({ 'x-api-key': 'k-anth', 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' })
  })

  it('Custom: <base>/models, a Bearer header only when a key is entered', async () => {
    const fetchFn = vi.fn(async () => ok({ data: [{ id: 'm1' }] }))
    await listModels({ provider: 'custom', apiKey: '', baseUrl: 'http://localhost:11434/v1/' }, { fetchFn })
    const [url, init] = fetchFn.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('http://localhost:11434/v1/models')
    expect(init.headers).not.toHaveProperty('Authorization')
    await listModels({ provider: 'custom', apiKey: 'sk-1', baseUrl: 'http://localhost:11434/v1' }, { fetchFn })
    expect((fetchFn.mock.calls[1] as unknown as [string, RequestInit])[1].headers).toMatchObject({ Authorization: 'Bearer sk-1' })
  })

  it('Gemini follows the next page token', async () => {
    const fetchFn = vi.fn()
      .mockResolvedValueOnce(ok({ models: [{ name: 'models/gemini-a', supportedGenerationMethods: ['generateContent'] }], nextPageToken: 'T2' }))
      .mockResolvedValueOnce(ok({ models: [{ name: 'models/gemini-b', supportedGenerationMethods: ['generateContent'] }] }))
    expect(await listModels({ provider: 'gemini', apiKey: 'AIza-x' }, { fetchFn: fetchFn as unknown as typeof fetch })).toEqual(['gemini-a', 'gemini-b'])
    expect(String(fetchFn.mock.calls[1]![0])).toContain('pageToken=T2')
  })

  it('says why in a few words: rejected key, no list at that address, unreachable server, empty list', async () => {
    const why = (fetchFn: typeof fetch) => listModels({ provider: 'openai', apiKey: 'bad-' + Math.random() }, { fetchFn }).catch((e: Error) => e.message)
    expect(await why(async () => new Response('', { status: 401 }))).toBe('the key was rejected (HTTP 401)')
    expect(await why(async () => new Response('', { status: 404 }))).toBe('this address has no model list (HTTP 404)')
    expect(await why(async () => { throw new TypeError('Failed to fetch') })).toBe('the server could not be reached')
    expect(await why(async () => ok({ data: [] }))).toBe('the list was empty')
    expect(await listModels({ provider: 'custom', apiKey: '' }, { fetchFn: vi.fn() as unknown as typeof fetch }).catch((e: Error) => e.message)).toBe('enter the Base URL first')
  })

  it('an answer of null is an empty list, not a crash', async () => {
    const why = await listModels({ provider: 'openai', apiKey: 'null-body-' + Math.random() }, { fetchFn: async () => new Response('null', { status: 200 }) }).catch((e: Error) => e.message)
    expect(why).toBe('the list was empty')
  })

  it('caches per provider, address and key; refresh asks again', async () => {
    const fetchFn = vi.fn(async () => ok({ data: [{ id: 'gpt-x' }] }))
    const req = { provider: 'openai' as const, apiKey: 'cache-test-key' }
    await listModels(req, { fetchFn })
    await listModels(req, { fetchFn })
    expect(fetchFn).toHaveBeenCalledTimes(1)
    await listModels(req, { fetchFn, refresh: true })
    expect(fetchFn).toHaveBeenCalledTimes(2)
    await listModels({ ...req, apiKey: 'other-key' }, { fetchFn })
    expect(fetchFn).toHaveBeenCalledTimes(3)
  })
})

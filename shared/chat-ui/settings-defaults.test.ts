import { afterEach, describe, expect, it, vi } from 'vitest'

// settings.ts reads the injected globals once, when it is first imported, so each case imports a fresh copy.
const g = globalThis as { __opendocsAiDefaults?: unknown }
async function freshSettings() {
  vi.resetModules()
  return (await import('../web-src/app-shell/settings')).getSettings()
}

describe('starting AI settings (issue #151)', () => {
  afterEach(() => {
    delete g.__opendocsAiDefaults
    localStorage.clear()
  })

  it('without policy aiDefaults: the custom slot with the repo test values', async () => {
    const s = await freshSettings()
    expect(s.ai.provider).toBe('custom')
    expect(s.ai.providers.custom).toEqual({ baseUrl: 'http://127.0.0.1:9000/v1', apiKey: 'test', model: 'test-model' })
  })

  it("with policy aiDefaults: that provider, its url, model and key, and none of the repo's test values", async () => {
    g.__opendocsAiDefaults = { provider: 'custom', baseUrl: 'https://llm.contoso.local/v1', model: 'qwen3', apiKey: null }
    const s = await freshSettings()
    expect(s.ai.provider).toBe('custom')
    expect(s.ai.providers.custom).toEqual({ baseUrl: 'https://llm.contoso.local/v1', apiKey: '', model: 'qwen3' })

    g.__opendocsAiDefaults = { provider: 'anthropic', apiKey: 'sk-ant-shared' }
    const a = await freshSettings()
    expect(a.ai.provider).toBe('anthropic')
    expect(a.ai.providers.anthropic.apiKey).toBe('sk-ant-shared')
    expect(a.ai.providers.anthropic.model).toBe('') // no built-in default model any more (issue #212): the user picks one from the provider's list
  })

  it('policy viewImages reaches the slot; left out it stays unset, so the provider default applies', async () => {
    g.__opendocsAiDefaults = { provider: 'custom', baseUrl: 'https://llm.contoso.local/v1', viewImages: true }
    expect((await freshSettings()).ai.providers.custom.viewImages).toBe(true)
    g.__opendocsAiDefaults = { provider: 'custom', baseUrl: 'https://llm.contoso.local/v1', viewImages: null }
    expect((await freshSettings()).ai.providers.custom.viewImages).toBeUndefined()
  })

  it('an unknown provider is ignored', async () => {
    g.__opendocsAiDefaults = { provider: 'mistral', model: 'x' }
    expect((await freshSettings()).ai.providers.custom.model).toBe('test-model')
  })

  it('what the user saved wins over the policy', async () => {
    localStorage.setItem('airchat-settings', JSON.stringify({ ai: { provider: 'openai', providers: { openai: { apiKey: '', model: 'gpt-4o' } } } }))
    g.__opendocsAiDefaults = { provider: 'custom', baseUrl: 'https://llm.contoso.local/v1', model: 'qwen3' }
    const s = await freshSettings()
    expect(s.ai.provider).toBe('openai')
    expect(s.ai.providers.openai.model).toBe('gpt-4o')
  })
})

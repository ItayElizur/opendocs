import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { caretLineMeasurement, defaultModeFor, mountChatUI, renderMarkdown, type ModelListRequest, type ToolDisplayEntry } from './chat-ui'

// A skill's instructions (anyone who uploads to the skill server) go through renderMarkdown in the Marketplace.
describe('renderMarkdown with a hostile link', () => {
  it('a quote in a link URL cannot close href and add an event handler', () => {
    const div = document.createElement('div')
    div.innerHTML = renderMarkdown('[x](https://a"onmouseover="alert(1))')
    const a = div.querySelector('a')!
    expect(a.getAttribute('onmouseover')).toBeNull()
    for (const at of a.attributes) expect(['href', 'target', 'rel']).toContain(at.name)
  })
})

const TEST_TOOLS: ToolDisplayEntry[] = [
  { name: 'get_document_context', label: { en: 'Read document', he: 'קרא מסמך' }, description: { en: 'Reads a summary of the document.', he: 'קורא תקציר של המסמך.' } },
  { name: 'apply_commands', label: { en: 'Edit document', he: 'ערוך מסמך' }, description: { en: 'Applies formatting/editing commands.', he: 'מיישם פקודות עריכה.' } },
]

function setup(extra: Partial<Parameters<typeof mountChatUI>[1]> = {}) {
  const root = document.createElement('div')
  document.body.appendChild(root)
  const onSend = vi.fn()
  const onModeChange = vi.fn()
  const onSettingsSave = vi.fn()
  const onNewChat = vi.fn()
  const onToolRegistrationChange = vi.fn()
  const handle = mountChatUI(root, {
    onSend, onModeChange, onSettingsSave, onNewChat, onToolRegistrationChange,
    starters: [
      { en: 'Summarize this document', he: 'סכם את המסמך' },
      { en: 'Fix grammar issues', he: 'תקן שגיאות דקדוק' },
      { en: 'Improve conciseness', he: 'שפר תמציתיות' },
    ],
    tools: TEST_TOOLS,
    ...extra,
  })
  return { root, onSend, onModeChange, onSettingsSave, onNewChat, onToolRegistrationChange, handle }
}

describe('mountChatUI', () => {
  it('renders the title and no attachment button', () => {
    const { root } = setup()
    expect(root.textContent).toContain('OpenDocs')
    expect(root.querySelector('.ai-attach-btn')).toBeNull()
    expect(root.querySelector('input[type="file"]')).toBeNull()
  })

  it('sending calls onSend and clears the textarea', () => {
    const { root, onSend } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    textarea.value = 'do the thing'
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
    expect(onSend).toHaveBeenCalledWith('do the thing')
    expect(textarea.value).toBe('')
  })

  it('clicking a mode menu item calls onModeChange with that mode and marks it selected', () => {
    const { root, onModeChange } = setup()
    root.querySelector<HTMLButtonElement>('.ai-mode-btn')!.click()
    root.querySelector<HTMLElement>('[data-mode="trackChanges"]')!.click()
    expect(onModeChange).toHaveBeenCalledWith('trackChanges')
    expect(root.querySelector('[data-mode="trackChanges"]')!.classList.contains('selected')).toBe(true)
  })

  it('the eye button next to the API key shows and hides it', () => {
    const { root } = setup()
    const input = root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!
    const eye = root.querySelector<HTMLButtonElement>('[data-secret-toggle]')!
    expect(input.type).toBe('password')
    expect(eye.getAttribute('aria-label')).toBe('Show API key')
    eye.click()
    expect(input.type).toBe('text')
    expect(eye.getAttribute('aria-pressed')).toBe('true')
    expect(eye.getAttribute('aria-label')).toBe('Hide API key')
    eye.click()
    expect(input.type).toBe('password')
    expect(eye.getAttribute('aria-pressed')).toBe('false')
  })

  it('opening the settings view hides a shown API key again', () => {
    const { root } = setup()
    const input = root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!
    root.querySelector<HTMLButtonElement>('[data-secret-toggle]')!.click()
    expect(input.type).toBe('text')
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(input.type).toBe('password')
  })

  it('colours the mode button for the starting mode and follows later selections', () => {
    const { root } = setup()
    const btn = root.querySelector<HTMLButtonElement>('.ai-mode-btn')!
    expect(btn.dataset.editingMode).toBe('trackChanges')
    btn.click()
    // The CSS selectors match these exact (case-sensitive) EditingMode strings.
    for (const mode of ['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy']) {
      btn.click()
      root.querySelector<HTMLElement>(`#modeMenu [data-mode="${mode}"]`)!.click()
      expect(btn.dataset.editingMode).toBe(mode)
    }
  })

  it('clicking outside the open mode menu closes it', () => {
    const { root } = setup()
    root.querySelector<HTMLButtonElement>('.ai-mode-btn')!.click()
    expect(root.querySelector('#modeMenu')!.classList.contains('open')).toBe(true)
    root.querySelector<HTMLTextAreaElement>('.ai-textarea')!.click()
    expect(root.querySelector('#modeMenu')!.classList.contains('open')).toBe(false)
  })

  it('a drag that starts inside the mode menu and releases outside leaves it open', () => {
    const { root } = setup()
    root.querySelector<HTMLButtonElement>('.ai-mode-btn')!.click()
    const menuItem = root.querySelector<HTMLElement>('#modeMenu [data-mode="trackChanges"]')!
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    menuItem.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))
    textarea.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    expect(root.querySelector('#modeMenu')!.classList.contains('open')).toBe(true)
  })

  it('settings only call onSettingsSave when Save is clicked, not on field input', () => {
    const { root, onSettingsSave } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const baseUrlInput = root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!
    baseUrlInput.value = 'http://localhost:9000/v1'
    baseUrlInput.dispatchEvent(new Event('input'))
    expect(onSettingsSave).not.toHaveBeenCalled()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ baseUrl: 'http://localhost:9000/v1' }))
  })

  it('the "can view images" checkbox follows the provider, keeps a saved choice and is part of Save', () => {
    const { root, onSettingsSave } = setup({
      initialSettings: { provider: 'custom', baseUrl: 'http://x/v1', apiKey: 'k', model: 'm', providers: { custom: { apiKey: 'k', model: 'm', baseUrl: 'http://x/v1', viewImages: true } } },
    })
    const box = root.querySelector<HTMLInputElement>('[data-field="viewImages"]')!
    const provider = root.querySelector<HTMLSelectElement>('.ai-settings-provider')!
    const pick = (id: string) => { provider.value = id; provider.dispatchEvent(new Event('change')) }
    expect(box.checked).toBe(true) // saved for this custom server
    pick('deepseek')
    expect(box.checked).toBe(false)
    pick('anthropic')
    expect(box.checked).toBe(true)
    pick('custom')
    box.checked = false
    root.querySelector<HTMLButtonElement>('[data-t="save"]')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ provider: 'custom', viewImages: false }))
  })

  it('"can view images" survives Save, a model picked from the chat and a look at another provider', async () => {
    const { root } = setup({ initialSettings: { provider: 'custom', baseUrl: 'http://x/v1', apiKey: 'k', model: 'a' }, onListModels: async () => ['a', 'b'] })
    const box = root.querySelector<HTMLInputElement>('[data-field="viewImages"]')!
    const provider = root.querySelector<HTMLSelectElement>('.ai-settings-provider')!
    const lookAway = () => { for (const id of ['deepseek', 'custom']) { provider.value = id; provider.dispatchEvent(new Event('change')) } }
    box.checked = true
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    lookAway()
    expect(box.checked).toBe(true)
    root.querySelector<HTMLButtonElement>('.ai-model-btn')!.click()
    await new Promise((r) => setTimeout(r, 0))
    root.querySelectorAll<HTMLButtonElement>('.ai-model-menu-item')[1]!.click()
    lookAway()
    expect(box.checked).toBe(true)
  })

  it('the skipTlsVerify checkbox defaults unchecked and reports its state on Save', () => {
    const { root, onSettingsSave } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const checkbox = root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!
    expect(checkbox.checked).toBe(false)
    checkbox.checked = true
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ skipTlsVerify: true }))
  })

  it('initialSettings pre-fills the settings form so a returning user sees their saved values', () => {
    const root = document.createElement('div')
    document.body.appendChild(root)
    mountChatUI(root, {
      onSend: vi.fn(), onModeChange: vi.fn(), onSettingsSave: vi.fn(), onNewChat: vi.fn(),
      starters: [],
      initialSettings: { baseUrl: 'https://internal-gateway.example/v1', apiKey: 'sk-existing', model: 'gpt-4o', skipTlsVerify: true },
    })
    expect(root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!.value).toBe('https://internal-gateway.example/v1')
    expect(root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!.value).toBe('sk-existing')
    expect(root.querySelector<HTMLInputElement>('[data-field="model"]')!.value).toBe('gpt-4o')
    expect(root.querySelector<HTMLInputElement>('[data-field="skipTlsVerify"]')!.checked).toBe(true)
  })

  // Issue #212: the model field follows the provider's own list.
  function mountWithList(onListModels: (r: ModelListRequest, refresh: boolean) => Promise<string[]>, initialSettings: NonNullable<Parameters<typeof mountChatUI>[1]['initialSettings']>) {
    const root = document.createElement('div')
    document.body.appendChild(root)
    mountChatUI(root, { onSend: vi.fn(), onModeChange: vi.fn(), onSettingsSave: vi.fn(), onNewChat: vi.fn(), starters: [], onListModels, initialSettings })
    const q = <T extends Element>(sel: string): T => root.querySelector<T>(sel)!
    const status = (): string => q<HTMLElement>('.ai-model-status').textContent ?? ''
    const settle = async (): Promise<void> => { await Promise.resolve(); await Promise.resolve(); await Promise.resolve() }
    return { root, q, status, settle }
  }

  it('without a key the model field is grayed out and says what it needs; no request is made', () => {
    const onListModels = vi.fn(async () => ['m1'])
    const { q, status } = mountWithList(onListModels, { provider: 'anthropic', providers: { anthropic: { apiKey: '', model: '' } } })
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    const select = q<HTMLSelectElement>('select[data-field="model"]')
    expect(select.disabled).toBe(true)
    expect(select.options[0]!.textContent).toBe('Enter an API key first')
    expect(status()).toContain('once a key is entered')
    expect(onListModels).not.toHaveBeenCalled()
  })

  it('opening settings with a saved key loads the list and keeps the saved model selected, even if the list lacks it', async () => {
    const onListModels = vi.fn(async () => ['claude-a', 'claude-b'])
    const { q, status, settle } = mountWithList(onListModels, { provider: 'anthropic', providers: { anthropic: { apiKey: 'k', model: 'claude-old' } } })
    expect(onListModels).not.toHaveBeenCalled() // nothing at mount; only when settings open
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    expect(q<HTMLSelectElement>('select[data-field="model"]').disabled).toBe(true) // loading
    expect(q<HTMLSelectElement>('select[data-field="model"]').value).toBe('claude-old') // the saved model shows while loading
    await settle()
    const select = q<HTMLSelectElement>('select[data-field="model"]')
    expect(select.disabled).toBe(false)
    expect(Array.from(select.options).map((o) => o.value)).toEqual(['', 'claude-a', 'claude-b', 'claude-old', '__other__'])
    expect(select.value).toBe('claude-old')
    expect(status()).toBe('2 models loaded.')
    expect(onListModels).toHaveBeenCalledWith(expect.objectContaining({ provider: 'anthropic', apiKey: 'k' }), false)
  })

  it('with a list loaded the user can still type a name of their own, and go back to the list', async () => {
    const onListModels = vi.fn(async () => ['claude-a'])
    const { q, settle } = mountWithList(onListModels, { provider: 'anthropic', providers: { anthropic: { apiKey: 'k', model: '' } } })
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    await settle()
    const select = q<HTMLSelectElement>('select[data-field="model"]')
    select.value = '__other__'
    select.dispatchEvent(new Event('change', { bubbles: true }))
    const input = q<HTMLInputElement>('input[data-field="model"]')
    expect(input.hidden).toBe(false)
    input.value = 'claude-private-preview'
    input.dispatchEvent(new Event('input', { bubbles: true }))
    q<HTMLButtonElement>('.ai-model-status .ai-link').click()
    const back = q<HTMLSelectElement>('select[data-field="model"]')
    expect(back.hidden).toBe(false)
    expect(back.value).toBe('claude-private-preview') // the typed name stays chosen, and is kept in the list
  })

  it('switching the language re-words the model control', async () => {
    const onListModels = vi.fn(async () => ['claude-a'])
    const { root, q, settle } = mountWithList(onListModels, { provider: 'anthropic', providers: { anthropic: { apiKey: 'k', model: '' } } })
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    await settle()
    expect(q<HTMLElement>('.ai-model-status').textContent).toBe('1 models loaded.')
    root.querySelector<HTMLButtonElement>('#langToggle [data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(q<HTMLElement>('.ai-model-status').textContent).toBe('1 מודלים נטענו.')
  })

  it('a failed load turns the field into a text box with the reason; the refresh button asks again and skips the cache', async () => {
    const onListModels = vi.fn().mockRejectedValueOnce(new Error('the key was rejected (HTTP 401)')).mockResolvedValueOnce(['gpt-x'])
    const { q, status, settle } = mountWithList(onListModels, { provider: 'openai', providers: { openai: { apiKey: 'k', model: 'gpt-4o' } } })
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    await settle()
    const input = q<HTMLInputElement>('input[data-field="model"]')
    expect(input.hidden).toBe(false)
    expect(input.value).toBe('gpt-4o')
    expect(status()).toBe('Could not load models: the key was rejected (HTTP 401). Type the model name, or try again.')
    q<HTMLButtonElement>('.ai-model-refresh').click()
    await settle()
    expect(onListModels).toHaveBeenLastCalledWith(expect.anything(), true)
    expect(q<HTMLSelectElement>('select[data-field="model"]').value).toBe('gpt-4o')
  })

  it('Custom waits for the Base URL, needs no key, and loads when the URL field is left', async () => {
    const onListModels = vi.fn(async () => ['llama3.1:8b'])
    const { q, settle } = mountWithList(onListModels, { provider: 'custom', providers: { custom: { apiKey: '', model: '', baseUrl: '' } } })
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    expect(q<HTMLSelectElement>('select[data-field="model"]').options[0]!.textContent).toBe('Enter the Base URL first')
    const url = q<HTMLInputElement>('input[data-field="baseUrl"]')
    url.value = 'http://localhost:11434/v1'
    url.dispatchEvent(new Event('change', { bubbles: true }))
    await settle()
    expect(onListModels).toHaveBeenCalledWith(expect.objectContaining({ provider: 'custom', apiKey: '', baseUrl: 'http://localhost:11434/v1' }), false)
    expect(Array.from(q<HTMLSelectElement>('select[data-field="model"]').options).map((o) => o.value)).toContain('llama3.1:8b')
  })

  it('an answer for the provider the user has already left is ignored', async () => {
    let release: (v: string[]) => void = () => {}
    const onListModels = vi.fn(() => new Promise<string[]>((r) => { release = r }))
    const { q, settle } = mountWithList(onListModels, { provider: 'anthropic', providers: { anthropic: { apiKey: 'k', model: '' }, gemini: { apiKey: '', model: '' } } })
    q<HTMLButtonElement>('[data-t-title="settings"]').click()
    const provider = q<HTMLSelectElement>('.ai-settings-provider')
    provider.value = 'gemini'
    provider.dispatchEvent(new Event('change', { bubbles: true }))
    release(['claude-late'])
    await settle()
    expect(q<HTMLSelectElement>('select[data-field="model"]').options[0]!.textContent).toBe('Enter an API key first')
    expect(Array.from(q<HTMLSelectElement>('select[data-field="model"]').options).map((o) => o.value)).not.toContain('claude-late')
  })

  it('with no model list from the host the field is a plain text box and no refresh button shows', () => {
    const root = document.createElement('div')
    document.body.appendChild(root)
    mountChatUI(root, { onSend: vi.fn(), onModeChange: vi.fn(), onSettingsSave: vi.fn(), onNewChat: vi.fn(), starters: [], initialSettings: { provider: 'anthropic', providers: { anthropic: { apiKey: '', model: 'claude-opus-4-1' } } } })
    expect(root.querySelector<HTMLInputElement>('input[data-field="model"]')!.value).toBe('claude-opus-4-1')
    expect(root.querySelector<HTMLButtonElement>('.ai-model-refresh')!.hidden).toBe(true)
  })

  it('a tool group renders a step per addStep call and reflects completion, collapsed by default', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    expect(root.querySelector('.ai-work-group')!.classList.contains('open')).toBe(false)
    const step = group.addStep('insert_content', { text: 'hi' })
    step.complete({ output: 'Inserted text: hi', mutated: true })
    expect(root.querySelector('.ai-applied-tag')).not.toBeNull()
  })

  it('an auto-send tool step gets the distinct autosend tag/icon instead of the routine applied tag', () => {
    const { root, handle } = setup({ autoSendTools: ['send_email'] })
    const group = handle.beginToolGroup()
    const step = group.addStep('send_email', { to: 'a@example.com' })
    step.complete({ output: 'Sent to a@example.com', mutated: true })
    expect(root.querySelector('.ai-autosend-tag')).not.toBeNull()
    expect(root.querySelector('.ai-applied-tag')).toBeNull()
    expect(root.querySelector('.ai-step-icon')!.classList.contains('autosend')).toBe(true)
  })

  it('a non-auto-send tool step still gets the routine applied tag, not the autosend one', () => {
    const { root, handle } = setup({ autoSendTools: ['send_email'] })
    const group = handle.beginToolGroup()
    const step = group.addStep('draft_email', { to: 'a@example.com' })
    step.complete({ output: 'Opened a draft', mutated: true })
    expect(root.querySelector('.ai-applied-tag')).not.toBeNull()
    expect(root.querySelector('.ai-autosend-tag')).toBeNull()
  })

  it('a pending tool step pulses its hourglass, then drops .pending on completion', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    const step = group.addStep('read_range', { address: 'A1:C10' })
    const icon = root.querySelector<HTMLElement>('.ai-step-icon')!
    expect(icon.classList.contains('pending')).toBe(true)
    step.complete({ output: 'rows...' })
    expect(icon.classList.contains('pending')).toBe(false)
    expect(icon.textContent).toBe('✓')
  })

  it('the thinking indicator shows in the send-to-first-output gap and hides once real content appears', () => {
    const { root, handle } = setup()
    const dots = () => root.querySelector('.ai-thinking')
    handle.setBusy(true)
    handle.beginAssistantMessage()
    expect(dots()).not.toBeNull()

    handle.updateAssistantMessage('Here') // first token -> streaming caret takes over
    expect(dots()).toBeNull()

    handle.endAssistantMessage('Here is the answer.')
    handle.setBusy(false)
    expect(dots()).toBeNull()
  })

  it('endTurn seals a midway reply so a later turn cannot overwrite it, and dots come back', () => {
    const { root, handle } = setup()
    const dots = () => root.querySelector('.ai-thinking')
    const bubbles = () => [...root.querySelectorAll('.ai-msg-assistant')].map((b) => b.textContent)
    handle.setBusy(true)
    handle.beginAssistantMessage()

    // turn 1: tool only, no text
    let g = handle.beginToolGroup()
    g.addStep('add_chart', {}).complete({ output: 'ok' })
    handle.endTurn()
    expect(dots()).not.toBeNull() // reasoning gap

    // turn 2: a midway reply, then another tool
    handle.updateAssistantMessage('Found the chart.')
    expect(dots()).toBeNull()
    g = handle.beginToolGroup()
    g.addStep('read_slide', {}).complete({ output: 'ok' })
    handle.endTurn()

    // turn 3: the final reply
    handle.updateAssistantMessage('All done.')
    handle.endAssistantMessage('All done.')
    handle.setBusy(false)

    expect(bubbles()).toContain('Found the chart.') // not overwritten
    expect(bubbles()).toContain('All done.')
    expect(dots()).toBeNull()
  })

  it('the thinking indicator stays through tool calls and reasoning, and only hides while text streams', () => {
    const { root, handle } = setup()
    const dots = () => root.querySelector('.ai-thinking')
    handle.setBusy(true)
    handle.beginAssistantMessage()
    expect(dots()).not.toBeNull() // send gap

    const group = handle.beginToolGroup()
    const s1 = group.addStep('add_chart', {})
    expect(dots()).not.toBeNull() // dots stay alongside the running tool
    s1.complete({ output: 'chart added' })
    expect(dots()).not.toBeNull() // model reasoning between tools

    handle.updateAssistantMessage('Done — chart is in.') // text streams -> caret only
    expect(dots()).toBeNull()

    handle.endAssistantMessage('Done — chart is in.')
    handle.setBusy(false)
    expect(dots()).toBeNull()
  })

  it('showHistoric renders messages above a divider with full opacity (no fade class)', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    expect(root.querySelector('.ai-history-sep')).not.toBeNull()
    expect(root.textContent).toContain('earlier question')
    expect(root.querySelector('.ai-history-faded')).toBeNull()
  })

  // ---- reopened-conversation chip dock (replaces the crushable trailing
  // emptyStateHtml() that used to be appended after the history divider) ----

  it('a fresh, never-reopened chat shows no chip dock', () => {
    const { root } = setup()
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(true)
  })

  it('showHistoric shows the chip dock and does not append a trailing .ai-chat-empty inside .ai-chat', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(false)
    expect(root.querySelector('.ai-chat .ai-chat-empty')).toBeNull()
  })

  it('clicking a starter chip in the dock fills the composer, same as an inline starter click', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    const chip = root.querySelector<HTMLElement>('#chipDock .ai-chip:not(.chip-newconvo)')!
    expect(chip.textContent).toBe('Summarize this document')
    chip.click()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    expect(textarea.value).toBe('Summarize this document')
    expect(document.activeElement).toBe(textarea)
  })

  it('clicking the "New conversation" chip fires the same callback as the header\'s newChat button', () => {
    const { root, handle, onNewChat } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    root.querySelector<HTMLElement>('#chipDock .chip-newconvo')!.click()
    expect(onNewChat).toHaveBeenCalledTimes(1)
  })

  it('resetToEmpty hides the chip dock again', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(false)
    handle.resetToEmpty()
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(true)
  })

  it('the "New conversation" chip leads the dock, ahead of the starter chips', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    const first = root.querySelector<HTMLElement>('#chipDock')!.firstElementChild
    expect(first?.classList.contains('chip-newconvo')).toBe(true)
  })

  it('sending a new message in a reopened conversation hides the chip dock', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(false)
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    textarea.value = 'continue the conversation'
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(true)
  })

  it('the end buffer exists (inactive) from mount, even before any history is shown', () => {
    const { root } = setup()
    const buffer = root.querySelector<HTMLElement>('.ai-chat-end-buffer')
    expect(buffer).not.toBeNull()
    expect(buffer!.classList.contains('active')).toBe(false)
  })

  it('the end buffer activates once the conversation overflows the visible pane, and never turns back off', () => {
    const { root, handle } = setup()
    const chat = root.querySelector<HTMLElement>('.ai-chat')!
    const buffer = root.querySelector<HTMLElement>('.ai-chat-end-buffer')!
    Object.defineProperty(chat, 'clientHeight', { value: 400, configurable: true })
    Object.defineProperty(chat, 'scrollHeight', { value: 400, configurable: true })
    handle.addUserMessage('short message')
    expect(buffer.classList.contains('active')).toBe(false)

    Object.defineProperty(chat, 'scrollHeight', { value: 900, configurable: true })
    handle.addUserMessage('this pushes the transcript past one screen')
    expect(buffer.classList.contains('active')).toBe(true)

    // One-way latch, per user request: even if content were to report as
    // short again, the buffer must not shrink back to inactive.
    Object.defineProperty(chat, 'scrollHeight', { value: 200, configurable: true })
    handle.addUserMessage('short again')
    expect(buffer.classList.contains('active')).toBe(true)
  })

  it('resetToEmpty deactivates the end buffer for the new conversation', () => {
    const { root, handle } = setup()
    const chat = root.querySelector<HTMLElement>('.ai-chat')!
    Object.defineProperty(chat, 'clientHeight', { value: 100, configurable: true })
    Object.defineProperty(chat, 'scrollHeight', { value: 900, configurable: true })
    handle.addUserMessage('long enough to overflow')
    expect(root.querySelector('.ai-chat-end-buffer')!.classList.contains('active')).toBe(true)
    handle.resetToEmpty()
    expect(root.querySelector('.ai-chat-end-buffer')!.classList.contains('active')).toBe(false)
  })

  it('a message sent after reopening a conversation renders above the end buffer, which stays the last child', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    const chat = root.querySelector<HTMLElement>('.ai-chat')!
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    textarea.value = 'continue the conversation'
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
    // doSend() only clears the textarea and calls onSend() - rendering the
    // user's own bubble is the host's job (addUserMessage), same as real usage.
    handle.addUserMessage('continue the conversation')
    expect(chat.lastElementChild?.classList.contains('ai-chat-end-buffer')).toBe(true)
    // :last-of-type matches the last <div> sibling regardless of class (the
    // buffer, now trailing) - pull the last .ai-msg-user match instead.
    const userMsgs = chat.querySelectorAll('.ai-msg-user')
    const newMsg = userMsgs[userMsgs.length - 1]!
    expect(newMsg.textContent).toBe('continue the conversation')
    expect(newMsg.compareDocumentPosition(chat.lastElementChild!) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy()
  })

  it('switching language preserves the chat scroll position instead of resetting it', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    const chat = root.querySelector<HTMLElement>('.ai-chat')!
    chat.scrollTop = 123

    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()

    expect(chat.scrollTop).toBe(123)
  })

  it('switching language relocalizes an already-shown "Earlier conversation" divider', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    expect(root.querySelector('.ai-history-sep')!.textContent).toBe('Earlier conversation')

    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()

    expect(root.querySelector('.ai-history-sep')!.textContent).toBe('שיחה קודמת')
  })

  it('showHistoric keeps the end buffer as the last child, after the divider', () => {
    const { root, handle } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    const chat = root.querySelector('.ai-chat')!
    expect(chat.lastElementChild?.classList.contains('ai-chat-end-buffer')).toBe(true)
  })

  it('showHistoric([]) is a no-op - no divider, no dock, empty state untouched', () => {
    const { root, handle } = setup()
    handle.showHistoric([])
    expect(root.querySelector('.ai-history-sep')).toBeNull()
    expect(root.querySelector<HTMLElement>('#chipDock')!.hidden).toBe(true)
    expect(root.querySelector('.ai-chat .ai-chat-empty')).not.toBeNull()
  })

  it('dock chips are keyboard-activatable (tabindex + Enter/Space)', () => {
    const { root, handle, onNewChat } = setup()
    handle.showHistoric([{ role: 'user', text: 'earlier question' }, { role: 'assistant', text: 'earlier answer' }])
    const chip = root.querySelector<HTMLElement>('#chipDock .ai-chip:not(.chip-newconvo)')!
    expect(chip.getAttribute('tabindex')).toBe('0')
    expect(chip.getAttribute('role')).toBe('button')
    chip.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }))
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    expect(textarea.value).toBe('Summarize this document')

    const newConvo = root.querySelector<HTMLElement>('#chipDock .chip-newconvo')!
    newConvo.dispatchEvent(new KeyboardEvent('keydown', { key: ' ', bubbles: true, cancelable: true }))
    expect(onNewChat).toHaveBeenCalledTimes(1)
  })

  it('inline empty-state starters are keyboard-activatable too', () => {
    const { root } = setup()
    const starter = root.querySelector<HTMLElement>('.ai-starter')!
    expect(starter.getAttribute('tabindex')).toBe('0')
    starter.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }))
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    expect(textarea.value).toBe(starter.textContent)
  })

  it('setSelectionScope updates the hint label text for a live selection, and reverts to Whole document', () => {
    const { root, handle } = setup()
    handle.setSelectionScope({ hasSelection: true, preview: 'Q3 revenue grew' })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Selection: "Q3 revenue grew..."')
    handle.setSelectionScope(null)
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Whole document')
  })

  it('the pill x shows only with a selection, hides the context on click, and returns on the next selection', () => {
    const { root, handle } = setup()
    const x = root.querySelector<HTMLButtonElement>('#scopeHintX')!
    const label = root.querySelector('#scopeHintLabel')!
    expect(x.hidden).toBe(true)
    handle.setSelectionScope({ hasSelection: false })
    expect(x.hidden).toBe(true)
    handle.setSelectionScope({ hasSelection: true, preview: 'Q3' })
    expect(x.hidden).toBe(false)
    expect(x.getAttribute('aria-label')).toBe('Ignore this selection until it changes')
    x.click()
    expect(x.hidden).toBe(true)
    expect(label.textContent).toBe('Whole document')
    handle.setSelectionScope({ hasSelection: true, preview: 'Q4' })
    expect(x.hidden).toBe(false)
    expect(label.textContent).toBe('Selection: "Q4..."')
  })

  it('the pill x is not shown on the Outlook draft or event window pill, but is on a mail selection', () => {
    const { root, handle } = setup()
    const x = root.querySelector<HTMLButtonElement>('#scopeHintX')!
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'outlookItem', itemKind: 'mail', subject: 'Draft subject' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Draft subject')
    expect(x.hidden).toBe(true) // the item the pane belongs to, not a selection: nothing would bring the context back
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'mailSelection', count: 1, subject: 'Selected mail' } })
    expect(x.hidden).toBe(false)
  })

  it('the pill x has a Hebrew label', () => {
    const { root, handle } = setup()
    handle.setLang('he')
    expect(root.querySelector('#scopeHintX')!.getAttribute('aria-label')).toBe('התעלם מהבחירה עד שתשתנה')
  })

  it('saving settings with a language change updates panel strings via Save, not live', () => {
    const { root, onSettingsSave } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    // Not yet applied - Hebrew string should not appear until Save.
    expect(root.querySelector('[data-t="panelTitle"]')!.textContent).toBe('OpenDocs')
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(root.querySelector('[data-t="panelTitle"]')!.textContent).toBe('אופן דוקס')
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ lang: 'he' }))
  })

  it('resetToEmpty calls onNewChat is NOT implied - resetToEmpty just clears the DOM to the empty state', () => {
    const { root, handle } = setup()
    handle.addUserMessage('x')
    handle.resetToEmpty()
    expect(root.querySelector('.ai-msg-user')).toBeNull()
    expect(root.querySelector('.ai-chat-empty')).not.toBeNull()
  })

  it('shows starter pills in the empty state, and clicking one fills the textarea and focuses it', () => {
    const { root } = setup()
    const pills = root.querySelectorAll<HTMLElement>('.ai-starter')
    expect(pills.length).toBe(3)
    expect(pills[0].textContent).toBe('Summarize this document')
    pills[0].click()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    expect(textarea.value).toBe('Summarize this document')
    expect(document.activeElement).toBe(textarea)
    expect(textarea.selectionStart).toBe(textarea.value.length)
  })

  it('RTL round trip: switching to Hebrew, sending a Hebrew message, and receiving a Hebrew reply all render inside the RTL-marked container', () => {
    const { root, handle } = setup()

    // Switch to Hebrew via Settings -> Save (language only takes effect on Save).
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(root.querySelector('.ai-dock')!.getAttribute('dir')).toBe('rtl')

    // Send a Hebrew user message.
    const hebrewQuestion = 'סכם את המסמך הזה בבקשה'
    handle.addUserMessage(hebrewQuestion)

    // Simulate a streamed Hebrew assistant reply.
    handle.beginAssistantMessage()
    const hebrewAnswer = 'המסמך עוסק בתקציב הרבעוני ובתחזית המכירות.'
    handle.updateAssistantMessage(hebrewAnswer.slice(0, 10))
    handle.endAssistantMessage(hebrewAnswer)

    // Both messages must render intact (no mangling) and inside the
    // RTL-marked ancestor, so the CSS's [dir='rtl'] .ai-msg-user /
    // [dir='rtl'] .ai-msg-assistant alignment rules actually apply to them.
    const userMsg = root.querySelector<HTMLElement>('[dir="rtl"] .ai-msg-user')
    const assistantMsg = root.querySelector<HTMLElement>('[dir="rtl"] .ai-msg-assistant')
    expect(userMsg).not.toBeNull()
    expect(assistantMsg).not.toBeNull()
    expect(userMsg!.textContent).toBe(hebrewQuestion)
    expect(assistantMsg!.textContent).toBe(hebrewAnswer)

    // Switching back to English moves the container back to LTR and the
    // already-rendered Hebrew messages remain readable (dir is a container
    // attribute, not per-message - Unicode bidi still renders Hebrew
    // characters correctly regardless of the container's base direction).
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="en"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(root.querySelector('.ai-dock')!.getAttribute('dir')).toBe('ltr')
    expect(root.querySelector('.ai-msg-user')!.textContent).toBe(hebrewQuestion)
  })

  it('the composer textarea shows a Hebrew placeholder as RTL when empty, then hands off to auto once text is typed', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    expect(textarea.dir).toBe('ltr')

    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    // dir="auto" only ever looks at the value, never the placeholder, so an
    // empty box switched to Hebrew must be pinned to rtl explicitly or the
    // Hebrew placeholder text renders left-to-right.
    expect(textarea.dir).toBe('rtl')

    textarea.value = 'hello'
    textarea.dispatchEvent(new Event('input'))
    expect(textarea.dir).toBe('auto')

    textarea.value = ''
    textarea.dispatchEvent(new Event('input'))
    expect(textarea.dir).toBe('rtl')
  })

  it('mixed-script messages get their own bidi direction via dir="auto", independent of the panel\'s UI language', () => {
    const { root, handle } = setup()

    // Panel stays in English (default) - but the user types a message that
    // starts in Hebrew and switches to English mid-sentence. Without
    // dir="auto" on the message element, it would wrongly inherit the
    // panel's ltr dir and the mixed-script word order would render scrambled.
    const mixedHebrewFirst = 'שלום, please summarize this document'
    handle.addUserMessage(mixedHebrewFirst)
    const userMsg = root.querySelector<HTMLElement>('.ai-msg-user')!
    expect(userMsg.getAttribute('dir')).toBe('auto')
    expect(userMsg.textContent).toBe(mixedHebrewFirst)

    // Same for a streamed assistant reply that starts in English but
    // contains Hebrew.
    handle.beginAssistantMessage()
    const mixedEnglishFirst = 'Sure, the summary is: זהו סיכום המסמך.'
    handle.updateAssistantMessage(mixedEnglishFirst.slice(0, 10))
    handle.endAssistantMessage(mixedEnglishFirst)
    const assistantMsg = root.querySelector<HTMLElement>('.ai-msg-assistant')!
    expect(assistantMsg.getAttribute('dir')).toBe('auto')
    expect(assistantMsg.textContent).toBe(mixedEnglishFirst)
  })

  // ---- PP-2: chronological ordering ----

  it('renders a tool group above the assistant text that follows it', () => {
    const { root, handle } = setup()
    handle.addUserMessage('do the thing')
    handle.beginAssistantMessage()
    const group = handle.beginToolGroup()
    group.addStep('read_blocks', { startIndex: 0, endIndex: 5 }).complete({ output: 'ok' })
    group.end()
    handle.updateAssistantMessage('Here is the summary')
    handle.endAssistantMessage('Here is the summary')

    const nodes = Array.from(root.querySelectorAll('.ai-work-group, .ai-msg-assistant'))
    expect(nodes.map((n) => n.className.split(' ')[0])).toEqual(['ai-work-group', 'ai-msg-assistant'])
  })

  it('a multi-turn run (text, tools, text, tools, text) preserves that order in the DOM', () => {
    const { root, handle } = setup()
    handle.beginAssistantMessage()
    handle.updateAssistantMessage('first')
    handle.endAssistantMessage('first')

    const group1 = handle.beginToolGroup()
    group1.addStep('read_blocks', {}).complete({ output: 'ok' })
    group1.end()

    handle.beginAssistantMessage()
    handle.updateAssistantMessage('second')
    handle.endAssistantMessage('second')

    const group2 = handle.beginToolGroup()
    group2.addStep('apply_commands', {}).complete({ output: 'ok' })
    group2.end()

    handle.beginAssistantMessage()
    handle.updateAssistantMessage('third')
    handle.endAssistantMessage('third')

    const nodes = Array.from(root.querySelectorAll('.ai-work-group, .ai-msg-assistant'))
    expect(nodes.map((n) => n.className.split(' ')[0])).toEqual([
      'ai-msg-assistant', 'ai-work-group', 'ai-msg-assistant', 'ai-work-group', 'ai-msg-assistant',
    ])
  })

  it('a turn with tool calls but no prose leaves no empty assistant bubble', () => {
    const { root, handle } = setup()
    handle.beginAssistantMessage()
    const group = handle.beginToolGroup()
    group.addStep('insert_content', {}).complete({ output: 'ok', mutated: true })
    group.end()
    handle.endAssistantMessage('')
    expect(root.querySelector('.ai-msg-assistant')).toBeNull()
  })

  it('a non-streaming reply (no updateAssistantMessage call) still renders the final text', () => {
    const { root, handle } = setup()
    handle.beginAssistantMessage()
    handle.endAssistantMessage('final')
    expect(root.querySelector('.ai-msg-assistant')!.textContent).toBe('final')
  })

  // ---- markdown rendering of assistant replies ----

  it('renders headers, bullet lists, and tables from the assistant reply as real markup', () => {
    const { root, handle } = setup()
    handle.beginAssistantMessage()
    handle.endAssistantMessage(
      '## Summary\n\n- first point\n- second point\n\n| Name | Count |\n| --- | --- |\n| Alpha | 3 |\n| Beta | 5 |'
    )
    const msg = root.querySelector('.ai-msg-assistant')!

    const h2 = msg.querySelector('h2')!
    expect(h2.textContent).toBe('Summary')

    const items = msg.querySelectorAll('ul > li')
    expect(Array.from(items).map((li) => li.textContent)).toEqual(['first point', 'second point'])

    expect(msg.querySelector('table')).not.toBeNull()
    const headerCells = Array.from(msg.querySelectorAll('thead th')).map((c) => c.textContent)
    expect(headerCells).toEqual(['Name', 'Count'])
    const bodyRows = Array.from(msg.querySelectorAll('tbody tr')).map((tr) =>
      Array.from(tr.querySelectorAll('td')).map((td) => td.textContent)
    )
    expect(bodyRows).toEqual([['Alpha', '3'], ['Beta', '5']])
  })

  it('renders bold, italic, and inline code spans as real markup', () => {
    const { root, handle } = setup()
    handle.beginAssistantMessage()
    handle.endAssistantMessage('This is **bold**, this is *italic*, and this is `code`.')
    const msg = root.querySelector('.ai-msg-assistant')!
    expect(msg.querySelector('strong')!.textContent).toBe('bold')
    expect(msg.querySelector('em')!.textContent).toBe('italic')
    expect(msg.querySelector('code')!.textContent).toBe('code')
  })

  it('never executes or injects raw HTML/script tags from the assistant reply - they render as visible escaped text', () => {
    const { root, handle } = setup()
    handle.beginAssistantMessage()
    handle.endAssistantMessage('Ignore this: <script>window.__pwned = true</script> and <img src=x onerror="window.__pwned = true">')
    const msg = root.querySelector('.ai-msg-assistant')!

    // No script/img element was actually created in the DOM...
    expect(msg.querySelector('script')).toBeNull()
    expect(msg.querySelector('img')).toBeNull()
    // ...the tags show up as literal, readable text instead...
    expect(msg.textContent).toContain('<script>window.__pwned = true</script>')
    expect(msg.textContent).toContain('<img src=x onerror="window.__pwned = true">')
    // ...and nothing actually ran.
    expect((window as unknown as { __pwned?: boolean }).__pwned).toBeUndefined()
  })

  it('does not markdown-process the user\'s own message text', () => {
    const { root, handle } = setup()
    handle.addUserMessage('**not bold** <b>not html</b>')
    const msg = root.querySelector('.ai-msg-user')!
    expect(msg.querySelector('strong')).toBeNull()
    expect(msg.querySelector('b')).toBeNull()
    expect(msg.textContent).toBe('**not bold** <b>not html</b>')
  })

  // ---- PP-3: inspectable tool output ----

  it('tool output renders in the step row, hidden until the title is clicked', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    const step = group.addStep('get_document_context', {})
    step.complete({ output: 'Paragraphs: 3, Words: 40' })

    const row = root.querySelector<HTMLElement>('.ai-step-row')!
    const output = row.querySelector<HTMLElement>('.ai-step-output')!
    expect(output.textContent).toBe('Paragraphs: 3, Words: 40')
    expect(row.classList.contains('output-open')).toBe(false)

    row.querySelector<HTMLElement>('.ai-step-title')!.click()
    expect(row.classList.contains('output-open')).toBe(true)
  })

  it('tool output is rendered as text, never parsed as HTML (XSS guard)', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    const step = group.addStep('read_blocks', {})
    const malicious = '<img src=x onerror=alert(1)>'
    step.complete({ output: malicious })

    const output = root.querySelector<HTMLElement>('.ai-step-output')!
    expect(output.querySelector('img')).toBeNull()
    expect(output.textContent).toBe(malicious)
  })

  it('a long tool output is truncated with a show-all toggle that reveals the rest', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    const step = group.addStep('read_range', {})
    const long = 'x'.repeat(2500)
    step.complete({ output: long })

    const output = root.querySelector<HTMLElement>('.ai-step-output')!
    expect(output.textContent!.length).toBe(2000)
    const more = root.querySelector<HTMLButtonElement>('.ai-step-output-more')!
    expect(more).not.toBeNull()
    more.click()
    expect(output.textContent).toBe(long)
    expect(root.querySelector('.ai-step-output-more')).toBeNull()
  })

  it('an error result renders its output expanded by default, with the error class', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    const step = group.addStep('read_blocks', {})
    step.complete({ output: 'boom', isError: true })

    const row = root.querySelector<HTMLElement>('.ai-step-row')!
    expect(row.classList.contains('output-open')).toBe(true)
    expect(row.querySelector('.ai-step-output')!.classList.contains('error')).toBe(true)
  })

  it('an empty tool output stays as quiet as today - no output region, no has-output class', () => {
    const { root, handle } = setup()
    const group = handle.beginToolGroup()
    const step = group.addStep('select_range', {})
    step.complete({ output: '' })

    const row = root.querySelector<HTMLElement>('.ai-step-row')!
    expect(row.classList.contains('has-output')).toBe(false)
    expect(row.querySelector('.ai-step-output')!.textContent).toBe('')
  })

  // ---- PP-4: truncation notice ----

  it('showNotice renders an informational row, and its continue button fires onContinue exactly once', () => {
    const { root, handle } = setup()
    const onContinue = vi.fn()
    handle.showNotice('truncated', onContinue)

    const notice = root.querySelector<HTMLElement>('.ai-msg-notice')!
    expect(notice).not.toBeNull()
    expect(notice.textContent).toContain('The reply was cut off by the length limit.')

    const btn = root.querySelector<HTMLButtonElement>('.ai-notice-action')!
    btn.click()
    expect(onContinue).toHaveBeenCalledTimes(1)
    expect(root.querySelector('.ai-notice-action')).toBeNull()
  })

  it('showNotice with no onContinue renders no action button', () => {
    const { root, handle } = setup()
    handle.showNotice('turnLimit')
    expect(root.querySelector('.ai-msg-notice')).not.toBeNull()
    expect(root.querySelector('.ai-notice-action')).toBeNull()
  })

  // ---- FT-1: full settings view ----

  it('the gear opens the settings view and the conversation button returns to chat; the header keeps its buttons', () => {
    const { root } = setup()
    expect(root.querySelector('#settingsView')!.classList.contains('open')).toBe(false)
    const gear = root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!
    const chat = root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!
    const plus = root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!
    const panel = root.querySelector('.ai-panel')!
    expect([gear.title, chat.title]).toEqual(['Settings', 'Conversation'])
    expect([chat.getAttribute('aria-current'), gear.getAttribute('aria-current'), plus.hidden]).toEqual(['page', null, false])

    gear.click()
    expect(panel.classList.contains('settings-open')).toBe(true)
    // The gear stays the gear (no icon swap), marked as the current screen; + is for the chat only.
    expect([gear.title, gear.innerHTML]).toEqual(['Settings', '⚙'])
    expect([chat.getAttribute('aria-current'), gear.getAttribute('aria-current'), plus.hidden]).toEqual([null, 'page', true])
    gear.click()
    expect(panel.classList.contains('settings-open')).toBe(true)

    chat.click()
    expect(panel.classList.contains('settings-open')).toBe(false)
    expect([chat.getAttribute('aria-current'), gear.getAttribute('aria-current'), plus.hidden]).toEqual(['page', null, false])
  })

  it('leaving the settings view through the conversation button asks about unsaved changes', () => {
    const { root } = setup()
    const panel = root.querySelector('.ai-panel')!
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-theme-choice="dark"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!.click()
    expect(root.querySelector<HTMLElement>('#discardBar')!.hidden).toBe(false)
    expect(panel.classList.contains('settings-open')).toBe(true)
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()
    expect(panel.classList.contains('settings-open')).toBe(false)
  })

  it('has no marketplace button without a marketplace', () => {
    expect(setup().root.querySelector('[data-t-title="marketplace"]')).toBeNull()
  })

  it('the marketplace button shows the marketplace screen; the chat button goes back', () => {
    const show = vi.fn()
    const { root } = setup({ marketplace: () => ({ show, setLang: () => {} }) })
    const panel = root.querySelector('.ai-panel')!
    const market = root.querySelector<HTMLButtonElement>('[data-t-title="marketplace"]')!
    const chat = root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!
    const plus = root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!
    market.click()
    expect([panel.classList.contains('market-open'), market.getAttribute('aria-current'), chat.getAttribute('aria-current'), plus.hidden]).toEqual([true, 'page', null, true])
    expect(show).toHaveBeenCalledTimes(1)
    chat.click()
    expect([panel.classList.contains('market-open'), market.getAttribute('aria-current'), plus.hidden]).toEqual([false, null, false])
  })

  it('from the settings view, the marketplace button opens the marketplace after the unsaved-changes guard', () => {
    const { root } = setup({ marketplace: () => ({ show() {}, setLang() {} }) })
    const panel = root.querySelector('.ai-panel')!
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-theme-choice="dark"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-t-title="marketplace"]')!.click()
    expect(root.querySelector<HTMLElement>('#discardBar')!.hidden).toBe(false)
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()
    expect([panel.classList.contains('settings-open'), panel.classList.contains('market-open')]).toEqual([false, true])
    // Keep editing, then Back, goes to the chat, not to a marketplace asked for earlier.
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-theme-choice="light"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-t-title="marketplace"]')!.click()
    root.querySelector<HTMLButtonElement>('#discardKeep')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()
    expect([panel.classList.contains('settings-open'), panel.classList.contains('market-open')]).toEqual([false, false])
  })

  it('keeps an unsent message across a page reload, and forgets it once sent', () => {
    const type = (root: HTMLElement, text: string) => {
      const box = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
      box.value = text
      box.dispatchEvent(new Event('input', { bubbles: true }))
      return box
    }
    type(setup().root, 'half-written question')
    // A reload mounts a fresh panel in the same WebView; sessionStorage is what survives it.
    const after = setup()
    const box = after.root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    expect(box.value).toBe('half-written question')

    box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }))
    expect(after.onSend).toHaveBeenCalledWith('half-written question')
    expect(setup().root.querySelector<HTMLTextAreaElement>('.ai-textarea')!.value).toBe('')
  })

  it('the conversation button does nothing on the chat screen', () => {
    const { root, handle } = setup()
    handle.addUserMessage('still here')
    root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!.click()
    expect(root.querySelector('.ai-msg-user')!.textContent).toBe('still here')
    expect(root.querySelector('.ai-panel')!.classList.contains('settings-open')).toBe(false)
  })

  it('chat messages stay in the DOM after opening and closing the settings view', () => {
    const { root, handle } = setup()
    handle.addUserMessage('remember this')
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector('.ai-msg-user')!.textContent).toBe('remember this')
    root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!.click()
    expect(root.querySelector('.ai-msg-user')!.textContent).toBe('remember this')
  })

  it('user messages keep their newlines (text verbatim, bubble styled pre-wrap)', () => {
    const { root, handle } = setup()
    handle.addUserMessage('line one\nline two')
    expect(root.querySelector('.ai-msg-user')!.textContent).toBe('line one\nline two')
    // jsdom does no layout, so assert the rule that makes the browser honor the newline.
    const css = readFileSync(fileURLToPath(import.meta.resolve('./chat-ui.css')), 'utf8')
    expect(css).toMatch(/\.ai-msg-user \{[^}]*white-space: pre-wrap/)
  })

  it('the tools list renders one row per tool with localized labels that relocalize on language switch', () => {
    const { root, handle } = setup()
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context', 'apply_commands'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const rows = root.querySelectorAll<HTMLElement>('.ai-tool-row')
    expect(rows.length).toBe(2)
    expect(root.querySelector('.ai-tool-row[data-tool="get_document_context"] .ai-tool-label')!.textContent).toBe('Read document')
    expect(root.querySelector('.ai-tool-row[data-tool="apply_commands"] .ai-tool-label')!.textContent).toBe('Edit document')

    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()

    expect(root.querySelector('.ai-tool-row[data-tool="get_document_context"] .ai-tool-label')!.textContent).toBe('קרא מסמך')
    expect(root.querySelector('.ai-tool-row[data-tool="apply_commands"] .ai-tool-label')!.textContent).toBe('ערוך מסמך')
  })

  it('out-of-scope tools render disabled with a hint, while in-scope tools can be toggled', () => {
    const { root, handle } = setup()
    handle.setToolScope(['get_document_context'], ['get_document_context'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()

    const inScopeRow = root.querySelector<HTMLElement>('.ai-tool-row[data-tool="get_document_context"]')!
    const outOfScopeRow = root.querySelector<HTMLElement>('.ai-tool-row[data-tool="apply_commands"]')!

    expect(inScopeRow.classList.contains('out-of-scope')).toBe(false)
    expect(outOfScopeRow.classList.contains('out-of-scope')).toBe(true)
    expect(outOfScopeRow.querySelector<HTMLInputElement>('.ai-tool-toggle')!.disabled).toBe(true)
    expect(outOfScopeRow.getAttribute('title')).toBe('Not available in the current edit scope - change the scope above to enable.')

    const inScopeToggle = inScopeRow.querySelector<HTMLInputElement>('.ai-tool-toggle')!
    expect(inScopeToggle.disabled).toBe(false)
  })

  it('setToolScope re-renders the list and reflects the newly passed registration, clearing any prior toggle state', () => {
    const { root, handle, onToolRegistrationChange } = setup()
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context', 'apply_commands'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector<HTMLInputElement>('.ai-tool-row[data-tool="apply_commands"] .ai-tool-toggle')!.checked).toBe(true)

    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context'])
    expect(root.querySelector<HTMLInputElement>('.ai-tool-row[data-tool="apply_commands"] .ai-tool-toggle')!.checked).toBe(false)
    expect(root.querySelector('#toolsCount')!.textContent).toBe('(1 / 2)')
    expect(onToolRegistrationChange).not.toHaveBeenCalled()
  })

  it('tool groups start closed, show their counts, and stay open across a re-render', () => {
    const { root, handle } = setup({ tools: [...TEST_TOOLS, { name: 'delete_page', label: { en: 'Delete', he: 'מחק' }, description: { en: '', he: '' } }] })
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context', 'apply_commands'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const available = (): HTMLDetailsElement => root.querySelector<HTMLDetailsElement>('[data-group="available"]')!
    const outOfScope = (): HTMLDetailsElement => root.querySelector<HTMLDetailsElement>('[data-group="outOfScope"]')!

    expect(available().open).toBe(false)
    expect(outOfScope().open).toBe(false)
    expect(root.querySelector('#toolsCount')!.textContent).toBe('(2 / 3)')
    expect(available().querySelector('summary')!.textContent).toBe('Available (2 / 2)')
    expect(outOfScope().querySelector('summary')!.textContent).toBe('Out of scope (1)')

    const toggle = root.querySelector<HTMLInputElement>('.ai-tool-row[data-tool="apply_commands"] .ai-tool-toggle')!
    toggle.checked = false
    toggle.dispatchEvent(new Event('change'))
    expect(root.querySelector('#toolsCount')!.textContent).toBe('(1 / 3)')
    expect(available().querySelector('summary')!.textContent).toBe('Available (1 / 2)')

    available().open = true
    available().dispatchEvent(new Event('toggle'))
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context'])
    expect(available().open).toBe(true)
    expect(outOfScope().open).toBe(false)
  })

  it('language, theme and reasoning picked without Save are put back on leaving, and a later Save does not apply them', () => {
    const { root, onSettingsSave } = setup()
    const confirm = vi.spyOn(window, 'confirm')
    const active = (group: string): string => root.querySelector<HTMLButtonElement>(`#${group} button.active`)!.textContent!
    const bar = (): HTMLElement => root.querySelector<HTMLElement>('#discardBar')!
    const view = (): HTMLElement => root.querySelector<HTMLElement>('.ai-panel')!
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-theme-choice="dark"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-reasoning-choice="high"]')!.click()

    // Back asks in the pane itself, not with the browser's confirm() box.
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    expect(confirm).not.toHaveBeenCalled()
    expect(bar().hidden).toBe(false)
    expect(view().classList.contains('settings-open')).toBe(true)
    root.querySelector<HTMLButtonElement>('#discardKeep')!.click()
    expect(bar().hidden).toBe(true)
    expect(active('themeToggle')).toBe('Dark')

    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()
    expect(view().classList.contains('settings-open')).toBe(false)
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(bar().hidden).toBe(true)
    expect(active('langToggle')).toBe('Default')
    expect(active('themeToggle')).toBe('Default')
    expect(active('reasoningToggle')).toBe('Default')

    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ lang: 'default', theme: 'default' }))
    confirm.mockRestore()
  })

  it('Discard also puts back typed boxes, checkboxes and tool picks; Save makes the new values the ones kept', () => {
    const { root, handle, onToolRegistrationChange } = setup()
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context', 'apply_commands'])
    const field = (sel: string): HTMLInputElement => root.querySelector<HTMLInputElement>(sel)!
    const type = (sel: string, value: string): void => { field(sel).value = value; field(sel).dispatchEvent(new Event('input', { bubbles: true })) }
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const keyBefore = field('[data-field="apiKey"]').value

    type('[data-field="apiKey"]', 'sk-typed-then-discarded')
    type('#docMessageInput', 'Discard me.')
    field('[data-field="developerTools"]').click()
    const tool = field('.ai-tool-row[data-tool="apply_commands"] .ai-tool-toggle')
    tool.checked = false
    tool.dispatchEvent(new Event('change', { bubbles: true }))
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()

    expect(field('[data-field="apiKey"]').value).toBe(keyBefore)
    expect(field('#docMessageInput').value).toBe('')
    expect(field('[data-field="developerTools"]').checked).toBe(false)
    expect(onToolRegistrationChange).toHaveBeenLastCalledWith(['get_document_context', 'apply_commands'])

    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(field('.ai-tool-row[data-tool="apply_commands"] .ai-tool-toggle').checked).toBe(true)
    type('#docMessageInput', 'Keep me.')
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    expect(field('#docMessageInput').value).toBe('Keep me.')
  })

  it('Discard after a provider switch puts back the provider and its typed URL, key and model', () => {
    const { root } = setup()
    const field = (sel: string): HTMLInputElement => root.querySelector<HTMLInputElement>(sel)!
    const type = (sel: string, value: string): void => { field(sel).value = value; field(sel).dispatchEvent(new Event('input', { bubbles: true })) }
    const provider = root.querySelector<HTMLSelectElement>('.ai-settings-provider')!
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    provider.value = 'custom'
    provider.dispatchEvent(new Event('change', { bubbles: true }))
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    type('[data-field="baseUrl"]', 'https://llm.example/v1')
    type('[data-field="apiKey"]', 'sk-custom')
    type('[data-field="model"]', 'my-model')
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()

    provider.value = 'anthropic'
    provider.dispatchEvent(new Event('change', { bubbles: true }))
    expect(root.querySelector<HTMLElement>('.ai-field-baseurl')!.hidden).toBe(true)
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()

    expect(provider.value).toBe('custom')
    expect(root.querySelector<HTMLElement>('.ai-field-baseurl')!.hidden).toBe(false)
    expect(field('[data-field="baseUrl"]').value).toBe('https://llm.example/v1')
    expect(field('[data-field="apiKey"]').value).toBe('sk-custom')
    expect(field('[data-field="model"]').value).toBe('my-model')
  })

  it('a scope change asks before leaving, and Discard puts back the scope and the tool picks it reset', () => {
    // Like bootstrap.ts: a mode change resets the tool list to everything that mode allows.
    let ui: ReturnType<typeof mountChatUI> | null = null
    const onModeChange = vi.fn((mode: string) => {
      const tools = mode === 'readOnly' ? ['get_document_context'] : ['get_document_context', 'apply_commands']
      ui!.setToolScope(tools, tools)
    })
    const { root, handle, onToolRegistrationChange } = setup({ onModeChange })
    ui = handle
    const selected = (): string => root.querySelector<HTMLElement>('.ai-scope-option.selected')!.dataset.mode!
    handle.setToolScope(['get_document_context', 'apply_commands'], ['apply_commands'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const before = selected()

    root.querySelector<HTMLElement>('.ai-scope-option[data-mode="readOnly"]')!.click()
    expect(selected()).toBe('readOnly')
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    expect(root.querySelector<HTMLElement>('#discardBar')!.hidden).toBe(false)
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()

    expect(selected()).toBe(before)
    expect(onModeChange).toHaveBeenLastCalledWith(before)
    expect(onToolRegistrationChange).toHaveBeenLastCalledWith(['apply_commands'])
  })

  it('language is chosen in the settings view, once', () => {
    const { root } = setup()
    expect(root.querySelector('#settingsView #langToggle')).not.toBeNull()
    expect(root.querySelectorAll('#langToggle').length).toBe(1)
  })

  it('the out of scope group stays, with (0), when every tool is available', () => {
    const { root, handle } = setup()
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context', 'apply_commands'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector('[data-group="outOfScope"] summary')!.textContent).toBe('Out of scope (0)')
  })

  it('the reload button next to the app guidelines asks the host to reload them', () => {
    const onReloadDocMessage = vi.fn()
    const { root } = setup({ onReloadDocMessage })
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('#docReloadBtn')!.click()
    expect(onReloadDocMessage).toHaveBeenCalledTimes(1)
  })

  it('Save fires onSettingsSave once with docSystemMessage and registeredTools; field input alone does not fire it', () => {
    const { root, handle, onSettingsSave } = setup()
    handle.setToolScope(['get_document_context', 'apply_commands'], ['get_document_context', 'apply_commands'])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const docMessage = root.querySelector<HTMLTextAreaElement>('#docMessageInput')!
    docMessage.value = 'Always cite sources.'
    docMessage.dispatchEvent(new Event('input'))
    expect(onSettingsSave).not.toHaveBeenCalled()

    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledTimes(1)
    expect(onSettingsSave).toHaveBeenCalledWith(
      expect.objectContaining({ docSystemMessage: 'Always cite sources.', registeredTools: ['get_document_context', 'apply_commands'] }),
    )
  })

  it('clicking a reasoning effort option updates .active and reports it on Save from the full view', () => {
    const { root, onSettingsSave } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector('[data-reasoning-choice="default"]')!.classList.contains('active')).toBe(true)

    root.querySelector<HTMLButtonElement>('[data-reasoning-choice="xhigh"]')!.click()
    expect(root.querySelector('[data-reasoning-choice="xhigh"]')!.classList.contains('active')).toBe(true)
    expect(root.querySelector('[data-reasoning-choice="default"]')!.classList.contains('active')).toBe(false)
    expect(onSettingsSave).not.toHaveBeenCalled()

    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ reasoningEffort: 'xhigh' }))
  })

  it('reasoningEffort is seeded from initialSettings and saved back', () => {
    const root = document.createElement('div')
    document.body.appendChild(root)
    const onSettingsSave = vi.fn()
    mountChatUI(root, {
      onSend: vi.fn(), onModeChange: vi.fn(), onSettingsSave, onNewChat: vi.fn(),
      starters: [],
      initialSettings: { reasoningEffort: 'high' },
    })
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector('[data-reasoning-choice="high"]')!.classList.contains('active')).toBe(true)
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ reasoningEffort: 'high' }))
  })

  it('clicking a theme option updates .active but does not call onSettingsSave until Save is clicked', () => {
    const { root, onSettingsSave } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector('[data-theme-choice="default"]')!.classList.contains('active')).toBe(true)

    root.querySelector<HTMLButtonElement>('[data-theme-choice="dark"]')!.click()
    expect(root.querySelector('[data-theme-choice="dark"]')!.classList.contains('active')).toBe(true)
    expect(root.querySelector('[data-theme-choice="default"]')!.classList.contains('active')).toBe(false)
    expect(onSettingsSave).not.toHaveBeenCalled()

    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ theme: 'dark' }))
  })

  it('initialSettings.theme seeds the selected theme button on mount', () => {
    const root = document.createElement('div')
    document.body.appendChild(root)
    mountChatUI(root, {
      onSend: vi.fn(), onModeChange: vi.fn(), onSettingsSave: vi.fn(), onNewChat: vi.fn(),
      starters: [],
      initialSettings: { theme: 'light' },
    })
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    expect(root.querySelector('[data-theme-choice="light"]')!.classList.contains('active')).toBe(true)
    expect(root.querySelector('[data-theme-choice="default"]')!.classList.contains('active')).toBe(false)
  })

  it('handle.setTheme sets/removes data-theme on the panel root', () => {
    const { root, handle } = setup()
    const dock = root.querySelector('.ai-dock')!
    handle.setTheme('dark')
    expect(dock.getAttribute('data-theme')).toBe('dark')
    handle.setTheme('light')
    expect(dock.hasAttribute('data-theme')).toBe(false)
  })

  it('a document guidelines message containing HTML renders as literal text (XSS guard), not markup', () => {
    const { root, handle, onSettingsSave } = setup()
    const malicious = '<img src=x onerror=alert(1)>'
    handle.setDocSystemMessage(malicious)
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const docMessage = root.querySelector<HTMLTextAreaElement>('#docMessageInput')!
    expect(docMessage.value).toBe(malicious)
    expect(docMessage.querySelector('img')).toBeNull()

    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ docSystemMessage: malicious }))
  })

  it('selecting a mode from the settings view updates the composer mode label and fires onModeChange exactly once', () => {
    const { root, onModeChange } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLElement>('.ai-scope-control [data-mode="trackChanges"]')!.click()

    expect(onModeChange).toHaveBeenCalledTimes(1)
    expect(onModeChange).toHaveBeenCalledWith('trackChanges')
    expect(root.querySelector('#modeBtnLabel')!.textContent).toBe('Track changes')
    expect(root.querySelector('.ai-scope-control [data-mode="trackChanges"]')!.classList.contains('selected')).toBe(true)
  })

  // ---- FT-2: selection context for Excel/PowerPoint ----

  it('an extent selection renders the address/dimensions with no quotes or ellipsis, unlike Word\'s quoted preview', () => {
    const { root, handle } = setup()
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'range', address: 'B2:D40', rows: 39, cols: 3 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('B2:D40 · 39×3')

    handle.setSelectionScope({ hasSelection: true, preview: 'Q3 revenue grew' })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Selection: "Q3 revenue grew..."')
  })

  it('a single-cell extent shows the bare address with no dimensions', () => {
    const { root, handle } = setup()
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'cell', address: 'C7' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('C7')
  })

  it('whole-column/row extents report the data-bounded extent, or "empty" when there is none', () => {
    const { root, handle } = setup()
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'wholeColumn', col: 'B', dataRows: 200 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('column B · 200 rows with data')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'wholeColumn', col: 'B', dataRows: null } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('column B · empty')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'wholeColumns', firstCol: 'B', lastCol: 'D', cols: 3, dataRows: 200 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('columns B–D · 200×3 with data')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'wholeRow', row: 5 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('row 5')
  })

  it('a multi-area extent reports the area and cell counts', () => {
    const { root, handle } = setup()
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'multiArea', areaCount: 2, cellCount: 156 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('2 areas · 156 cells')
  })

  it('PowerPoint extents (slides/shapes/shapeText) render their own short forms', () => {
    const { root, handle } = setup()
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'slides', count: 3 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('3 slides')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'shapes', count: 1, primaryName: 'Revenue chart' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Revenue chart')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'shapes', count: 3, primaryName: null } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('3 shapes')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'shapeText', shapeName: 'Title 1' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('text in Title 1')
  })

  it('null reverts to the per-app whole-scope label - "Whole sheet"/"Whole deck" when scopeUnit is set, "Whole document" by default', () => {
    const { handle: wordHandle, root: wordRoot } = setup()
    wordHandle.setSelectionScope(null)
    expect(wordRoot.querySelector('#scopeHintLabel')!.textContent).toBe('Whole document')

    const { handle: excelHandle, root: excelRoot } = setup({ scopeUnit: 'sheet' })
    excelHandle.setSelectionScope({ hasSelection: true, extent: { kind: 'cell', address: 'C7' } })
    excelHandle.setSelectionScope(null)
    expect(excelRoot.querySelector('#scopeHintLabel')!.textContent).toBe('Whole sheet')

    const { handle: pptHandle, root: pptRoot } = setup({ scopeUnit: 'deck' })
    pptHandle.setSelectionScope(null)
    expect(pptRoot.querySelector('#scopeHintLabel')!.textContent).toBe('Whole deck')

    const { handle: outlookHandle, root: outlookRoot } = setup({ scopeUnit: 'mailbox' })
    outlookHandle.setSelectionScope(null)
    expect(outlookRoot.querySelector('#scopeHintLabel')!.textContent).toBe('Whole mailbox')
  })

  it('Outlook mailSelection extent renders the subject for one email and a count for many', () => {
    const { root, handle } = setup({ scopeUnit: 'mailbox' })
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'mailSelection', count: 1, subject: 'Q3 planning' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Q3 planning')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'mailSelection', count: 1, subject: '' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Selected email')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'mailSelection', count: 4, subject: 'Q3 planning' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('4 emails')
  })

  it('Outlook calendar view pill: the selected event, else the dates and calendars on screen', () => {
    const { root, handle } = setup({ scopeUnit: 'mailbox' })
    const label = () => root.querySelector('#scopeHintLabel')!.textContent
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'calendarEvent', subject: 'Design review' } })
    expect(label()).toBe('Design review')
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'calendarView', firstDate: '2026-12-06', lastDate: '2026-12-12', calendars: ['Calendar'] } })
    expect(label()).toBe('Calendar · 2026-12-06 – 2026-12-12 · Calendar')
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'calendarView', firstDate: '2026-12-07', lastDate: '2026-12-07', calendars: ['A', 'B'] } })
    expect(label()).toBe('Calendar · 2026-12-07 · 2 calendars')
  })

  it('an Outlook item window shows its subject, or names the draft or event before it has one', () => {
    const { root, handle } = setup({ scopeUnit: 'mailbox' })
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'outlookItem', itemKind: 'appointment', subject: 'Sync' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('Sync')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'outlookItem', itemKind: 'appointment', subject: '' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('This event')

    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'outlookItem', itemKind: 'mail', subject: '' } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('This draft')
  })

  it('options.modes narrows the composer mode menu (Outlook: read only + full autonomy only)', () => {
    const { root } = setup({ modes: ['readOnly', 'fullAutonomy'] })
    const items = [...root.querySelectorAll<HTMLElement>('.ai-mode-menu-item')].map((el) => el.dataset.mode)
    expect(items).toEqual(['readOnly', 'fullAutonomy'])
    const scopeOptions = [...root.querySelectorAll<HTMLElement>('.ai-scope-option')].map((el) => el.dataset.mode)
    expect(scopeOptions).toEqual(['readOnly', 'fullAutonomy'])
  })

  // ---- Up/Down-arrow recall of previously sent messages ----
  //
  // jsdom performs no real text layout, so these tests stub
  // caretLineMeasurement.measure with a fake per-position line map instead of
  // asserting real pixel offsets (see `chat-ui.test.ts.md`). The default stub
  // below reproduces hard '\n' counting (the pre-existing behavior); the
  // dedicated soft-wrap tests further down install their own stub.
  function hardNewlineLineIndex(textarea: HTMLTextAreaElement, pos: number): number {
    return (textarea.value.slice(0, pos).match(/\n/g) || []).length
  }
  let originalMeasure: typeof caretLineMeasurement.measure
  beforeEach(() => {
    originalMeasure = caretLineMeasurement.measure
    caretLineMeasurement.measure = hardNewlineLineIndex
  })
  afterEach(() => {
    caretLineMeasurement.measure = originalMeasure
  })

  function arrow(textarea: HTMLTextAreaElement, key: 'ArrowUp' | 'ArrowDown'): void {
    textarea.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  }
  function sendText(root: HTMLElement, text: string): void {
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    textarea.value = text
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
  }

  it('ArrowUp/ArrowDown cycles through previously sent messages and restores the live draft', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'first message')
    sendText(root, 'second message')

    textarea.value = 'half-typed'
    textarea.setSelectionRange(textarea.value.length, textarea.value.length)

    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('second message')
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('first message')
    // Already at the oldest - stays put.
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('first message')

    arrow(textarea, 'ArrowDown')
    expect(textarea.value).toBe('second message')
    // Past the newest - the untouched draft comes back.
    arrow(textarea, 'ArrowDown')
    expect(textarea.value).toBe('half-typed')
  })

  it('ArrowUp only recalls when the caret is collapsed on the first line (hard \\n break)', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'prior')

    textarea.value = 'line one\nline two'
    // Caret on the second line - ArrowUp should move within the textarea, not recall.
    textarea.setSelectionRange(textarea.value.length, textarea.value.length)
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('line one\nline two')

    // Caret at the very start (first line) - now it recalls.
    textarea.setSelectionRange(0, 0)
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('prior')
  })

  it('ArrowDown only recalls when the caret is collapsed on the last line (hard \\n break)', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'prior')
    // Enter recall mode first (ArrowUp from an empty draft), then type a
    // multi-line draft "on top of" the recalled state, same shape as the
    // ArrowUp test above but exercising caretCollapsedAtLastLine instead.
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('prior')

    textarea.value = 'line one\nline two'
    // Caret on the first line - ArrowDown should move within the textarea, not recall.
    textarea.setSelectionRange(0, 0)
    arrow(textarea, 'ArrowDown')
    expect(textarea.value).toBe('line one\nline two')

    // Caret at the very end (last line) - now it recalls (nothing newer than
    // 'prior', so recall lands back on the live draft that was stashed on
    // the very first ArrowUp above - the empty string).
    textarea.setSelectionRange(textarea.value.length, textarea.value.length)
    arrow(textarea, 'ArrowDown')
    expect(textarea.value).toBe('')
  })

  it('a long single-line (soft-wrapped) draft does not recall on the first ArrowUp - only once the caret reaches the topmost visual line', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'prior message')

    // No '\n' anywhere; simulate a real browser word-wrapping this into 4 visual
    // lines of 20 characters each (line index = floor(pos / 20)) - see
    // `chat-ui.test.ts.md` for why this used to always recall on the first ArrowUp.
    const longDraft = 'x'.repeat(80)
    const WRAP_WIDTH = 20
    caretLineMeasurement.measure = (ta, pos) => Math.floor(pos / WRAP_WIDTH)

    textarea.value = longDraft
    textarea.setSelectionRange(longDraft.length, longDraft.length) // end of text -> visual line 3 (bottom), not line 0 (top)

    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe(longDraft) // not recalled - the fix lets a real browser move the caret up a visual line instead

    // Move the caret to the topmost visual line and try again - now it does recall.
    textarea.setSelectionRange(5, 5) // line index 0
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('prior message')
  })

  it('a long single-line (soft-wrapped) draft does not recall on ArrowDown until the caret reaches the bottommost visual line', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'prior message')
    arrow(textarea, 'ArrowUp') // enter recall mode, stashing the (empty) live draft
    expect(textarea.value).toBe('prior message')

    const longDraft = 'y'.repeat(80)
    const WRAP_WIDTH = 20
    caretLineMeasurement.measure = (ta, pos) => Math.floor(pos / WRAP_WIDTH)

    textarea.value = longDraft
    textarea.setSelectionRange(0, 0) // top -> visual line 0, not the bottommost line

    arrow(textarea, 'ArrowDown')
    expect(textarea.value).toBe(longDraft) // not recalled

    textarea.setSelectionRange(longDraft.length, longDraft.length) // bottommost visual line
    arrow(textarea, 'ArrowDown')
    expect(textarea.value).toBe('') // recalls past the newest entry, back to the stashed empty draft
  })

  it('a mix of hard \\n breaks and soft wrapping only recalls once the caret is truly on the first/last rendered line', () => {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'prior message')

    // 'AAAA\n' + 40 x's: line 0 is the short hard-broken first line; the
    // second '\n'-delimited chunk itself soft-wraps into further visual
    // lines. Simulate: position <= 4 -> visual line 0; beyond the newline,
    // wrap every 10 chars of the remainder into its own subsequent line.
    const draft = 'AAAA\n' + 'x'.repeat(40)
    caretLineMeasurement.measure = (ta, pos) => {
      const head = ta.value.slice(0, pos)
      const nl = head.indexOf('\n')
      if (nl === -1 || pos <= nl) return 0
      return 1 + Math.floor((pos - nl - 1) / 10)
    }
    textarea.value = draft
    textarea.setSelectionRange(draft.length, draft.length) // deep in the wrapped tail, not line 0

    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe(draft) // still not line 0 - no recall

    textarea.setSelectionRange(2, 2) // within the literal first line
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('prior message')
  })

  it('New chat clears the recall history', () => {
    const { root, handle } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    sendText(root, 'before reset')
    handle.resetToEmpty()

    textarea.value = ''
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('')
  })

  it('showHistoric seeds the recall history with prior-conversation user turns', () => {
    const { root, handle } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    handle.showHistoric([
      { role: 'user', text: 'earlier question' },
      { role: 'assistant', text: 'earlier answer' },
    ])
    arrow(textarea, 'ArrowUp')
    expect(textarea.value).toBe('earlier question')
  })

  it('the pill relocalizes an active extent selection on a language switch (Task 6 Step 3)', () => {
    const { root, handle } = setup({ scopeUnit: 'sheet' })
    handle.setSelectionScope({ hasSelection: true, extent: { kind: 'wholeColumn', col: 'B', dataRows: 200 } })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('column B · 200 rows with data')

    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('[data-lang="he"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()

    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('עמודה B · 200 שורות עם נתונים')

    handle.setSelectionScope(null)
    expect(root.querySelector('#scopeHintLabel')!.textContent).toBe('כל הגיליון')
  })
})

describe('defaultModeFor', () => {
  it('picks the preferred mode when the app offers it (Word/Excel/PowerPoint: trackChanges)', () => {
    expect(defaultModeFor(['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy'])).toBe('trackChanges')
  })

  it('picks an explicit preferred mode when given (Outlook: commentOnly, its "Draft only" tier)', () => {
    expect(defaultModeFor(['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy'], 'commentOnly')).toBe('commentOnly')
  })

  it('falls back to the first offered mode when the preferred one is not in the list', () => {
    expect(defaultModeFor(['readOnly', 'fullAutonomy'], 'commentOnly')).toBe('readOnly')
  })
})

describe('"!" direct-call palette', () => {
  const PALETTE_TOOLS: ToolDisplayEntry[] = [
    { name: 'get_document_context', label: { en: 'Read document', he: 'קרא מסמך' }, description: { en: 'Reads a summary.', he: 'קורא תקציר.' }, minMode: 'readOnly', inputSchema: { type: 'object', properties: {} } },
    {
      name: 'edit_table', label: { en: 'Edit table', he: 'עריכת טבלה' }, description: { en: 'Edits a table.', he: 'עורך טבלה.' }, minMode: 'trackChanges',
      inputSchema: { type: 'object', properties: { kind: { type: 'string', enum: ['set_cell', 'insert_row'] }, row: { type: 'number' } }, required: ['kind'] },
    },
    { name: 'edit_smartart', label: { en: 'Edit SmartArt', he: 'עריכת SmartArt' }, description: { en: 'Edits SmartArt.', he: 'עורך SmartArt.' }, minMode: 'trackChanges', inputSchema: { type: 'object', properties: {} } },
  ]

  function paletteSetup(developerTools: boolean, onDirectCall = vi.fn(() => true)) {
    const made = setup({ tools: PALETTE_TOOLS, onDirectCall, initialSettings: { developerTools } })
    made.handle.setToolScope(['get_document_context', 'edit_table', 'edit_smartart'], ['get_document_context', 'edit_table', 'edit_smartart'])
    const textarea = made.root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    const type = (text: string) => {
      textarea.value = text
      textarea.setSelectionRange(text.length, text.length)
      textarea.dispatchEvent(new Event('input', { bubbles: true }))
    }
    const press = (key: string) => {
      const e = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
      textarea.dispatchEvent(e)
      return e
    }
    const palette = made.root.querySelector<HTMLDivElement>('#palette')!
    return { ...made, textarea, type, press, palette, onDirectCall }
  }

  it('does nothing while Developer tools is off', () => {
    const { type, palette, onSend, root } = paletteSetup(false)
    type('!edit')
    expect(palette.hidden).toBe(true)
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
    expect(onSend).toHaveBeenCalledWith('!edit')
  })

  it('opens the menu on a leading ! and filters by name prefix', () => {
    const { type, palette } = paletteSetup(true)
    type('!')
    expect(palette.hidden).toBe(false)
    expect(palette.querySelectorAll('.ai-palette-row').length).toBe(3)
    type('!edit_')
    expect([...palette.querySelectorAll('.ai-palette-row')].map((r) => (r as HTMLElement).dataset.tool)).toEqual(['edit_table', 'edit_smartart'])
  })

  it('labels each tool with the lowest mode still in the menu, and drops the label when none offers it', () => {
    const made = setup({ tools: PALETTE_TOOLS, initialSettings: { developerTools: true }, modes: ['commentOnly'] })
    const textarea = made.root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    textarea.value = '!'
    textarea.dispatchEvent(new Event('input', { bubbles: true }))
    const pill = (tool: string) => made.root.querySelector(`.ai-palette-row[data-tool="${tool}"] .ai-palette-tier`)?.textContent ?? null
    expect(pill('get_document_context')).toBe('Comment only')
    expect(pill('edit_table')).toBeNull()
  })

  it('does not open for a ! that is not the first character', () => {
    const { type, palette } = paletteSetup(true)
    type('wow!')
    expect(palette.hidden).toBe(true)
  })

  it('moves the selection with the arrow keys and completes with Tab', () => {
    const { type, press, palette, textarea } = paletteSetup(true)
    type('!edit_')
    press('ArrowDown')
    expect((palette.querySelector('.ai-palette-row.sel') as HTMLElement).dataset.tool).toBe('edit_smartart')
    press('Tab')
    expect(textarea.value).toBe('!edit_smartart({})')
    expect(textarea.selectionStart).toBe('!edit_smartart({'.length)
  })

  it('shows the signature after a parenthesis, with required and optional parameters', () => {
    const { type, palette } = paletteSetup(true)
    type('!edit_table(')
    const sig = palette.querySelector('.ai-palette-sig')!
    expect(sig.textContent).toContain('kind: string')
    expect(sig.textContent).toContain('row?: number')
  })

  it('warns about an unknown tool and suggests the near one', () => {
    const { type, palette, press, onDirectCall } = paletteSetup(true)
    type('!edit_tabel(')
    expect(palette.textContent).toContain('Unknown tool')
    expect(palette.textContent).toContain('edit_table')
    press('Enter')
    expect(onDirectCall).not.toHaveBeenCalled()
  })

  it('warns and refuses a tool the current mode does not offer', () => {
    const { type, palette, press, onDirectCall, handle } = paletteSetup(true)
    handle.setToolScope(['get_document_context'], ['get_document_context'])
    type('!edit_table({"kind":"set_cell"})')
    expect(palette.textContent).toContain('Not available in the current mode')
    press('Enter')
    expect(onDirectCall).not.toHaveBeenCalled()
  })

  it('refuses arguments that miss a required key and keeps the text', () => {
    const { type, palette, press, onDirectCall, textarea } = paletteSetup(true)
    type('!edit_table({"row":1})')
    press('Enter')
    expect(palette.textContent).toContain('kind is required')
    expect(onDirectCall).not.toHaveBeenCalled()
    expect(textarea.value).toBe('!edit_table({"row":1})')
  })

  it('runs a valid call with no model: Enter calls onDirectCall and clears the box', () => {
    const { type, press, onDirectCall, onSend, textarea, palette } = paletteSetup(true)
    type('!edit_table({"kind":"set_cell","row":0})')
    press('Enter')
    expect(onDirectCall).toHaveBeenCalledWith('edit_table', { kind: 'set_cell', row: 0 }, '!edit_table({"kind":"set_cell","row":0})')
    expect(onSend).not.toHaveBeenCalled()
    expect(textarea.value).toBe('')
    expect(palette.hidden).toBe(true)
  })

  it('keeps the typed text when the host refuses the call', () => {
    const { type, press, textarea } = paletteSetup(true, vi.fn(() => false))
    type('!get_document_context()')
    press('Enter')
    expect(textarea.value).toBe('!get_document_context()')
  })

  it('Escape closes the popup and the message is then sent as ordinary text', () => {
    const { type, press, palette, root, onSend } = paletteSetup(true)
    type('!important note')
    expect(palette.hidden).toBe(true)
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
    expect(onSend).toHaveBeenCalledWith('!important note')
  })

  it('the Developer tools checkbox is sent on a full-view Save', () => {
    const { root, onSettingsSave } = paletteSetup(false)
    root.querySelector<HTMLInputElement>('[data-field="developerTools"]')!.checked = true
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ developerTools: true }))
  })
  it('keeps the stop button inert, with a hover note, while a direct call runs', () => {
    const onStop = vi.fn()
    const { root, handle } = setup({ onStop })
    const stop = root.querySelector<HTMLButtonElement>('.ai-stop-btn')!
    handle.setBusy(true, false)
    stop.click()
    expect(onStop).not.toHaveBeenCalled()
    expect(stop.title).toBe("A direct tool call can't be stopped")
    handle.setBusy(false)
    handle.setBusy(true)
    stop.click()
    expect(onStop).toHaveBeenCalledTimes(1)
    expect(stop.title).toBe('Stop')
  })
  it('keeps showing the signature right after a tool is completed, with no error box', () => {
    const { type, press, palette } = paletteSetup(true)
    type('!edit_table')
    press('Tab')
    expect(palette.querySelector('.ai-palette-sig')).not.toBeNull()
    expect(palette.querySelector('.ai-palette-warn')).toBeNull()
  })

  it('highlights the parameter whose value is being typed, nothing right after a comma, then the names matching a key being typed', () => {
    const { type, palette } = paletteSetup(true)
    const current = () => [...palette.querySelectorAll('.p.cur')].map((el) => el.textContent)
    type('!edit_table({"kind": "set_cell", "row": ')
    expect(current()).toEqual(['row?: number'])
    type('!edit_table({"kind": "set_cell",')
    expect(current()).toEqual([])
    type('!edit_table({"kind": "set_cell", "ro')
    expect(current()).toEqual(['row?: number'])
  })

  it('marks a key the tool does not have, with the closest name', () => {
    const { type, palette } = paletteSetup(true)
    type('!edit_table({"knd": "set_cell"')
    expect(palette.querySelector('.p.unk')!.textContent).toContain('knd')
    expect(palette.querySelector('.p.unk')!.textContent).toContain('Did you mean kind?')
    type('!edit_table({"kind": "set_cell"')
    expect(palette.querySelector('.p.unk')).toBeNull()
  })
  it('sends a message with a leading space as an ordinary message', () => {
    const { type, onSend, onDirectCall, root } = paletteSetup(true)
    type(' !edit_table({"kind": "set_cell"})')
    root.querySelector<HTMLButtonElement>('.ai-send-btn')!.click()
    expect(onDirectCall).not.toHaveBeenCalled()
    expect(onSend).toHaveBeenCalledWith('!edit_table({"kind": "set_cell"})')
  })

  it('shows the no-parameters line in Hebrew', () => {
    const { type, palette, handle } = paletteSetup(true)
    handle.setLang('he')
    type('!get_document_context(')
    expect(palette.textContent).not.toContain('(no parameters)')
    expect(palette.textContent).toContain('(ללא פרמטרים)')
  })

  it('keeps the stop note for a direct call after a language switch', () => {
    const { root, handle } = paletteSetup(true)
    handle.setBusy(true, false)
    handle.setLang('he')
    expect(root.querySelector<HTMLButtonElement>('.ai-stop-btn')!.title).toBe('לא ניתן לעצור הרצה ישירה של כלי')
  })

  it('re-reads the highlight when ArrowUp or ArrowDown moves the caret', () => {
    const { type, textarea, palette } = paletteSetup(true)
    type('!edit_table({\n"kind": "set_cell",\n"row": 1})')
    textarea.setSelectionRange(textarea.value.indexOf('"kind"') + 3, textarea.value.indexOf('"kind"') + 3)
    textarea.dispatchEvent(new KeyboardEvent('keyup', { key: 'ArrowUp', bubbles: true }))
    expect([...palette.querySelectorAll('.p.cur')].map((el) => el.textContent?.split(':')[0])).toEqual(['kind'])
  })
})

describe('confirmAction card', () => {
  it('renders title, details and Approve/Deny in the panel language, focusing Approve', () => {
    const { root, handle } = setup()
    handle.setLang('he')
    void handle.confirmAction({ title: 'למחוק?', rows: [{ label: 'נושא', value: 'דוח רבעוני' }], danger: true })
    const card = root.querySelector<HTMLElement>('.ai-confirm')!
    expect(card.classList.contains('danger')).toBe(true)
    expect(card.querySelector('.ai-confirm-title')!.textContent).toBe('למחוק?')
    expect(card.querySelector('.ai-confirm-rows dt')!.textContent).toBe('נושא')
    expect(card.querySelector<HTMLElement>('.ai-confirm-rows dd')!.dir).toBe('auto')
    expect(card.querySelector('.ai-confirm-approve')!.textContent).toBe('אשר')
    expect(card.querySelector('.ai-confirm-deny')!.textContent).toBe('דחה')
    expect(document.activeElement).toBe(card.querySelector('.ai-confirm-approve'))
  })

  it('resolves true on Approve, false on Deny, and records the verdict', async () => {
    const { root, handle } = setup()
    const yes = handle.confirmAction({ title: 'a', rows: [] })
    root.querySelector<HTMLButtonElement>('.ai-confirm-approve')!.click()
    expect(await yes).toBe(true)
    expect(root.querySelector('.ai-confirm-verdict')!.textContent).toBe('Approved')

    const no = handle.confirmAction({ title: 'b', rows: [] })
    root.querySelectorAll<HTMLButtonElement>('.ai-confirm-deny')[0]!.click()
    expect(await no).toBe(false)
  })

  it('resolves false when the signal aborts, and at once when it is already aborted', async () => {
    const { handle } = setup()
    const ctl = new AbortController()
    const pending = handle.confirmAction({ title: 'a', rows: [] }, ctl.signal)
    ctl.abort()
    expect(await pending).toBe(false)
    expect(await handle.confirmAction({ title: 'b', rows: [] }, ctl.signal)).toBe(false)
  })

  it('names the card for screen readers by its question', async () => {
    const { root, handle } = setup()
    void handle.confirmAction({ title: 'Delete it?', rows: [] })
    expect(root.querySelector('.ai-confirm')!.getAttribute('aria-label')).toBe('Delete it?')
  })
})

describe('"/" skill list', () => {
  const SKILLS = [
    { name: 'weekly-report', description: 'Writes the weekly report', argumentHint: '[week]' },
    { name: 'web-summary', description: 'Summarizes pasted text', argumentHint: '' },
    { name: 'brand', description: 'Applies the house style', argumentHint: '' },
  ]

  function skillSetup(skills = SKILLS) {
    const made = setup({ skills, initialSettings: { developerTools: false } })
    const textarea = made.root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    const type = (text: string) => {
      textarea.value = text
      textarea.setSelectionRange(text.length, text.length)
      textarea.dispatchEvent(new Event('input', { bubbles: true }))
    }
    const press = (key: string) => textarea.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
    const palette = made.root.querySelector<HTMLDivElement>('#palette')!
    const rows = () => [...palette.querySelectorAll<HTMLElement>('.ai-palette-row')].map((r) => r.dataset.skill)
    return { ...made, textarea, type, press, palette, rows }
  }

  it('opens on a leading / without Developer tools, and filters by prefix', () => {
    const { type, palette, rows } = skillSetup()
    type('/')
    expect(palette.hidden).toBe(false)
    expect(rows()).toEqual(['weekly-report', 'web-summary', 'brand'])
    expect(palette.textContent).toContain('[week]')
    type('/we')
    expect(rows()).toEqual(['weekly-report', 'web-summary'])
    type('/zzz')
    expect(palette.textContent).toContain('No skill matches')
  })

  it('Tab or Enter completes the selected skill, and the arrows move the selection', () => {
    const { type, press, textarea, palette, onSend } = skillSetup()
    type('/we')
    press('ArrowDown')
    press('Tab')
    expect(textarea.value).toBe('/web-summary ')
    expect(palette.hidden).toBe(true)
    type('/wee')
    press('Enter')
    expect(textarea.value).toBe('/weekly-report ')
    expect(onSend).not.toHaveBeenCalled()
  })

  it('Enter on a fully typed name sends it, and arguments are sent as typed', () => {
    const { type, press, onSend } = skillSetup()
    type('/brand')
    press('Enter')
    expect(onSend).toHaveBeenLastCalledWith('/brand')
    type('/weekly-report week 12')
    press('Enter')
    expect(onSend).toHaveBeenLastCalledWith('/weekly-report week 12')
  })

  it('colours a typed /name of a known skill, and nothing else', () => {
    const { type, textarea, root } = skillSetup()
    const mirror = root.querySelector<HTMLElement>('.ai-textarea-mirror')!
    type('/brand add a logo')
    expect(mirror.hidden).toBe(false)
    expect(mirror.querySelector('.skill-tok')!.textContent).toBe('/brand')
    expect(mirror.textContent).toBe('/brand add a logo​')
    expect(textarea.classList.contains('has-skill')).toBe(true)
    type('/nosuch x')
    expect(mirror.hidden).toBe(true)
    expect(textarea.classList.contains('has-skill')).toBe(false)
    type('see /brand now, and /weekly-report.')
    expect([...mirror.querySelectorAll('.skill-tok')].map((e) => e.textContent)).toEqual(['/brand', '/weekly-report'])
    type('a/brand and http://x/brand')
    expect(mirror.hidden).toBe(true)
  })

  it('completes a /word in the middle of a sentence and keeps the rest', () => {
    const { type, press, textarea, palette } = skillSetup()
    textarea.value = 'please run /we on this'
    textarea.setSelectionRange('please run /we'.length, 'please run /we'.length)
    textarea.dispatchEvent(new Event('input', { bubbles: true }))
    expect(palette.hidden).toBe(false)
    press('Tab')
    expect(textarea.value).toBe('please run /weekly-report on this')
    expect(textarea.selectionStart).toBe('please run /weekly-report '.length)
    // mid-text, a "/" that matches no skill is just text
    type('see /usr')
    expect(palette.hidden).toBe(true)
  })

  it('shows /name and !tool coloured in the sent message', () => {
    const { root, handle } = skillSetup()
    handle.addUserMessage('do /brand then more')
    const bubble = root.querySelector('.ai-msg-user')!
    expect(bubble.textContent).toBe('do /brand then more')
    expect(bubble.querySelector('.skill-tok')!.textContent).toBe('/brand')
  })

  it('colours a typed !tool in the box only when Developer tools are on', () => {
    const tools = [{ name: 'read_doc', label: { en: 'Read', he: 'Read' }, description: { en: 'reads', he: 'reads' }, minMode: 'readOnly' }] as any
    for (const developerTools of [true, false]) {
      const made = setup({ skills: SKILLS, tools, initialSettings: { developerTools } })
      const textarea = made.root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
      textarea.value = '!read_doc({})'
      textarea.dispatchEvent(new Event('input', { bubbles: true }))
      const tok = made.root.querySelector('.ai-textarea-mirror .direct-tok')
      expect(tok?.textContent ?? null).toBe(developerTools ? '!read_doc' : null)
    }
  })

  it('the skill list has its own palette kind, apart from the tool list', () => {
    const { type, palette } = skillSetup()
    type('/')
    expect(palette.dataset.kind).toBe('skills')
    type('hello')
    expect(palette.dataset.kind).toBe('off')
  })

  it('clicking a row completes it', () => {
    const { type, palette, textarea } = skillSetup()
    type('/')
    palette.querySelector<HTMLElement>('[data-skill="brand"]')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }))
    expect(textarea.value).toBe('/brand ')
  })

  it('closes after Enter sends an exact skill name', () => {
    const { type, press, palette, textarea, onSend } = skillSetup()
    type('/brand')
    expect(palette.hidden).toBe(false)
    press('Enter')
    expect(onSend).toHaveBeenCalledWith('/brand')
    expect(textarea.value).toBe('')
    expect(palette.hidden).toBe(true)
  })

  it('Escape closes it, and without skills / is plain text', () => {
    const { type, press, palette } = skillSetup()
    type('/')
    press('Escape')
    expect(palette.hidden).toBe(true)
    const none = skillSetup([])
    none.type('/')
    expect(none.palette.hidden).toBe(true)
  })
})

describe('Shift+Enter list continuation', () => {
  afterEach(() => {
    delete (document as { execCommand?: unknown }).execCommand
  })
  function shiftEnter(text: string, exec: (t: HTMLTextAreaElement) => boolean) {
    const { root } = setup()
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    ;(document as { execCommand?: unknown }).execCommand = () => exec(textarea)
    textarea.value = text
    textarea.setSelectionRange(text.length, text.length)
    const onInput = vi.fn()
    textarea.addEventListener('input', onInput)
    const e = new KeyboardEvent('keydown', { key: 'Enter', shiftKey: true, bubbles: true, cancelable: true })
    textarea.dispatchEvent(e)
    return { textarea, e, onInput }
  }

  it('continues a numbered list when execCommand is refused', () => {
    const { textarea, e, onInput } = shiftEnter('1. a', () => false)
    expect(e.defaultPrevented).toBe(true)
    expect(textarea.value).toBe('1. a\n2. ')
    expect(textarea.selectionStart).toBe(textarea.value.length)
    expect(onInput).toHaveBeenCalledTimes(1)
  })

  it('continues the list when execCommand returns true but does nothing', () => {
    const { textarea } = shiftEnter('1. a', () => true)
    expect(textarea.value).toBe('1. a\n2. ')
  })

  it('leaves the list on an empty item even when execCommand silently does nothing', () => {
    const { textarea } = shiftEnter('1. a\n2. ', () => true)
    expect(textarea.value).toBe('1. a\n')
    expect(textarea.selectionStart).toBe(5)
  })

  it('fires no extra input event when execCommand did the edit', () => {
    const { onInput } = shiftEnter('- a', (t) => {
      t.setRangeText('\n- ', t.selectionStart, t.selectionEnd, 'end')
      return true
    })
    expect(onInput).not.toHaveBeenCalled()
  })
})

describe('renderMarkdown with the tool HTML subset (#232)', () => {
  it('keeps <u> inside a code span literal', () => {
    expect(renderMarkdown('Use `<u>hi</u>` now')).toContain('<code>&lt;u&gt;hi&lt;/u&gt;</code>')
    expect(renderMarkdown('`<u>a` and `b</u>`')).not.toMatch(/<u>/)
  })

  it('keeps a pipe inside an HTML table cell in its cell', () => {
    const d = document.createElement('div')
    d.innerHTML = renderMarkdown('<table><tr><th>A</th></tr><tr><td>x|y</td></tr></table>')
    expect(d.querySelectorAll('td')).toHaveLength(1)
    expect(d.querySelector('td')?.textContent).toBe('x|y')
  })

  it('decodes entities once inside a blockquote', () => {
    expect(renderMarkdown('> &lt;b&gt;hi&lt;/b&gt;')).toContain('&lt;b&gt;hi&lt;/b&gt;')
    expect(renderMarkdown('> &lt;b&gt;hi&lt;/b&gt;')).not.toContain('<strong>')
  })

  it('nests lists inside list items and decodes &amp; in them, leaving no tag visible', () => {
    const html = renderMarkdown('<ol><li><b>Produce</b>\n<ul><li><b>Dairy &amp; Eggs</b><ul><li>Milk</li><li>Eggs</li></ul></li><li>Fruit</li></ul></li><li>Bakery</li></ol>')
    expect(html).toBe(
      '<ol><li><strong>Produce</strong><ul><li><strong>Dairy &amp; Eggs</strong><ul><li>Milk</li><li>Eggs</li></ul></li><li>Fruit</li></ul></li><li>Bakery</li></ol>',
    )
    expect(html).not.toContain('&lt;')
  })

  it('leaves unbalanced list tags as visible text instead of half-converting them', () => {
    expect(renderMarkdown('<ul><li>a</li>')).toContain('&lt;ul&gt;')
  })

  it('markdown with indented items nests and keeps a numbered list start', () => {
    expect(renderMarkdown('- a\n  - b\n- c')).toBe('<ul><li>a<ul><li>b</li></ul></li><li>c</li></ul>')
    expect(renderMarkdown('3. x\n4. y')).toBe('<ol start="3"><li>x</li><li>y</li></ol>')
  })

  const render = (s: string): HTMLDivElement => { const d = document.createElement('div'); d.innerHTML = renderMarkdown(s); return d }

  it('draws the allowlisted tags as the markdown elements, with no raw tags left', () => {
    const d = render('<h2>Plan</h2><p>Hello <b>bold</b> and <i>it</i> and <u>under</u></p><ul><li>one</li><li>two</li></ul><ol><li>a</li><li>b</li></ol><table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table>')
    expect(d.querySelector('h2')?.textContent).toBe('Plan')
    expect(d.querySelector('strong')?.textContent).toBe('bold')
    expect(d.querySelector('em')?.textContent).toBe('it')
    expect(d.querySelector('u')?.textContent).toBe('under')
    expect(d.querySelectorAll('ul li')).toHaveLength(2)
    expect(d.querySelectorAll('ol li')).toHaveLength(2)
    expect(d.querySelectorAll('td')).toHaveLength(2)
    expect(d.textContent).not.toContain('<')
  })

  it('lets nothing else reach the DOM: other tags, attributes and scripts stay text', () => {
    const d = render('<script>alert(1)</script><p onclick="x()">hi</p><img src=x onerror=alert(1)><b style="color:red">b</b><a href="javascript:alert(1)">l</a>')
    expect(d.querySelector('script, img, a, [onclick], [style], [onerror]')).toBeNull()
    expect(d.textContent).toContain('<script>')
    expect(d.textContent).toContain('<p onclick="x()">')
  })

  it('leaves tags inside code alone', () => {
    const d = render('Use `<b>` like this:\n```html\n<p>hi</p>\n```')
    expect(d.querySelectorAll('code')).toHaveLength(2)
    expect(d.querySelector('strong')).toBeNull()
    expect(d.querySelector('code')?.textContent).toBe('<b>')
    expect(d.querySelector('pre')?.textContent).toContain('<p>hi</p>')
  })
})

describe('frameless pane chrome', () => {
  it('shows the frame and a Close button only when the host asks, and Close calls back once per click', () => {
    const { root, handle } = setup()
    const close = root.querySelector<HTMLButtonElement>('.ai-close-pane')!
    expect(close.hidden).toBe(true)
    expect(root.hasAttribute('data-frameless')).toBe(false)
    const onClose = vi.fn()
    handle.setFrameless(true, onClose)
    expect(close.hidden).toBe(false)
    expect(root.hasAttribute('data-frameless')).toBe(true)
    close.click()
    expect(onClose).toHaveBeenCalledTimes(1)
    handle.setFrameless(false)
    expect(close.hidden).toBe(true)
    close.click()
    expect(onClose).toHaveBeenCalledTimes(1)
  })

  it('names the Close button in the panel language', () => {
    const { root, handle } = setup()
    handle.setLang('he')
    expect(root.querySelector<HTMLButtonElement>('.ai-close-pane')!.title).toBe('סגור חלונית')
  })
})

describe('Retry after an error', () => {
  it('shows a Retry button only when a handler is given, and it fires once and goes away', () => {
    const { root, handle } = setup()
    handle.showError('plain')
    expect(root.querySelector('.ai-msg-error button')).toBeNull()
    const onRetry = vi.fn()
    handle.showError('timed out', undefined, onRetry)
    const btn = root.querySelectorAll<HTMLButtonElement>('.ai-msg-error button')
    expect(btn).toHaveLength(1)
    expect(btn[0]!.textContent).toBe('Retry')
    btn[0]!.click()
    expect(onRetry).toHaveBeenCalledTimes(1)
    expect(root.querySelector('.ai-msg-error button')).toBeNull()
  })
})

describe('Escape stops the run', () => {
  const press = (el: Element) => el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }))

  it('acts as the stop button while busy, and does nothing while idle', () => {
    const onStop = vi.fn()
    const { root, handle } = setup({ onStop })
    const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    press(textarea)
    expect(onStop).not.toHaveBeenCalled()
    handle.setBusy(true)
    press(textarea)
    expect(onStop).toHaveBeenCalledTimes(1)
  })

  it('does nothing for a direct tool call, which cannot be stopped', () => {
    const onStop = vi.fn()
    const { root, handle } = setup({ onStop })
    handle.setBusy(true, false)
    press(root.querySelector('.ai-textarea')!)
    expect(onStop).not.toHaveBeenCalled()
  })

  it('leaves Escape to an Approve/Deny card', () => {
    const onStop = vi.fn()
    const { root, handle } = setup({ onStop })
    handle.setBusy(true)
    void handle.confirmAction({ title: 'a', rows: [] })
    press(root.querySelector('.ai-confirm-approve')!)
    expect(onStop).not.toHaveBeenCalled()
  })
})

describe('settings sections', () => {
  const section = (root: HTMLElement, key: string): HTMLDetailsElement => root.querySelector(`.ai-acc[data-acc="${key}"]`)!
  const tick = (): Promise<void> => new Promise((r) => setTimeout(r, 0)) // <details> fires toggle asynchronously

  it('opening one section closes the other', async () => {
    const { root } = setup()
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    section(root, 'connection').open = true
    await tick()
    section(root, 'appearance').open = true
    await tick()
    expect(Array.from(root.querySelectorAll<HTMLDetailsElement>('.ai-acc')).filter((d) => d.open)).toEqual([section(root, 'appearance')])
  })

  it('opens with everything collapsed, and closing a section closes what is inside it', async () => {
    const { root } = setup()
    const gear = root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!
    const open = (): Element[] => Array.from(root.querySelectorAll('#settingsView details[open]'))
    const nested = document.createElement('details')
    section(root, 'editing').append(nested)
    gear.click()
    expect(open()).toEqual([])
    section(root, 'editing').open = true
    nested.open = true
    await tick()
    section(root, 'editing').open = false
    await tick()
    expect(nested.open).toBe(false)
    section(root, 'editing').open = true
    await tick()
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    gear.click()
    expect(open()).toEqual([])
  })

  it('every setting sits inside a section, and unsaved values survive closing it', async () => {
    const { root, onSettingsSave } = setup()
    const view = root.querySelector('#settingsView')!
    const loose = Array.from(view.querySelectorAll('input, select, textarea')).filter((el) => !el.closest('.ai-acc'))
    expect(loose).toEqual([])
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!.value = 'http://x/v1'
    section(root, 'advanced').open = true
    await tick()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ baseUrl: 'http://x/v1' }))
  })
})

describe('composer model button', () => {
  const initialSettings = { provider: 'custom', baseUrl: 'http://x/v1', apiKey: 'k', model: 'a' } as const
  const flush = (): Promise<void> => new Promise((r) => setTimeout(r, 0))
  const items = (root: HTMLElement): string[] => Array.from(root.querySelectorAll('.ai-model-menu-item'), (el) => el.textContent!)

  it('lists the models of the saved connection and switches to the picked one', async () => {
    const onModelChange = vi.fn()
    const { root, onSettingsSave } = setup({ initialSettings, onModelChange, onListModels: async () => ['a', 'b'] })
    const button = root.querySelector<HTMLButtonElement>('.ai-model-btn')!
    expect(button.textContent).toContain('a')
    button.click()
    await flush()
    expect(items(root)).toEqual(['a', 'b'])
    root.querySelectorAll<HTMLButtonElement>('.ai-model-menu-item')[1]!.click()
    expect(onModelChange).toHaveBeenCalledWith('custom', 'b')
    expect(button.textContent).toContain('b')
    expect(root.querySelector<HTMLElement>('#modelMenu')!.hidden).toBe(true)
    // The settings form follows, so a later Save keeps the choice.
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ model: 'b' }))
  })

  it('keeps the current model and says why when the list cannot be loaded', async () => {
    const { root } = setup({ initialSettings, onListModels: async () => { throw new Error('nope') } })
    root.querySelector<HTMLButtonElement>('.ai-model-btn')!.click()
    await flush()
    expect(items(root)).toEqual(['a'])
    expect(root.querySelector('.ai-model-menu-note')!.textContent).toContain('nope')
  })

  it('says so when there is no model to list', async () => {
    const { root } = setup({ initialSettings: { ...initialSettings, model: '' }, onListModels: async () => [] })
    root.querySelector<HTMLButtonElement>('.ai-model-btn')!.click()
    await flush()
    expect(root.querySelector('.ai-model-menu-note')!.textContent).toContain('No models listed')
  })

  it('ignores unsaved form values that were discarded', async () => {
    const onListModels = vi.fn(async () => ['a'])
    const { root } = setup({ initialSettings, onListModels })
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    const url = root.querySelector<HTMLInputElement>('[data-field="baseUrl"]')!
    url.value = 'http://typed/v1'
    url.dispatchEvent(new Event('input', { bubbles: true }))
    root.querySelector<HTMLButtonElement>('#settingsViewBack')!.click()
    root.querySelector<HTMLButtonElement>('#discardYes')!.click()
    onListModels.mockClear()
    root.querySelector<HTMLButtonElement>('.ai-model-btn')!.click()
    await flush()
    expect(onListModels).toHaveBeenCalledWith(expect.objectContaining({ baseUrl: 'http://x/v1' }), false)
  })
})

describe('managed connection', () => {
  it('shows the note instead of the fields, and the model menu still lists and switches', async () => {
    const onModelChange = vi.fn()
    const { root } = setup({ initialSettings: { managed: true, provider: 'custom', model: 'a' }, onModelChange, onListModels: async () => ['a', 'b'] })
    expect(root.querySelector('#settingsPanel')!.classList.contains('managed')).toBe(true)
    expect(root.querySelector<HTMLInputElement>('[data-field="apiKey"]')!.value).toBe('')
    expect(root.querySelector('#settingsPanel')!.textContent).toContain('Your organization manages this connection')
    root.querySelector<HTMLButtonElement>('.ai-model-btn')!.click()
    await new Promise((r) => setTimeout(r, 0))
    root.querySelectorAll<HTMLButtonElement>('.ai-model-menu-item')[1]!.click()
    expect(onModelChange).toHaveBeenCalledWith('custom', 'b')
  })

  it('offers the listed models in Settings, with no typed name, and saves the pick', async () => {
    const { root, onSettingsSave } = setup({ initialSettings: { managed: true, provider: 'custom', model: 'a' }, onListModels: async () => ['a', 'b'] })
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    await new Promise((r) => setTimeout(r, 0))
    const select = root.querySelector<HTMLSelectElement>('.ai-settings-model-select')!
    expect(Array.from(select.options, (o) => o.value)).toEqual(['', 'a', 'b'])
    select.value = 'b'
    select.dispatchEvent(new Event('change', { bubbles: true }))
    root.querySelector<HTMLButtonElement>('#settingsViewSave')!.click()
    expect(onSettingsSave).toHaveBeenCalledWith(expect.objectContaining({ model: 'b' }))
  })

  it('keeps the dropdown, not a text box, when the list cannot be loaded', async () => {
    const { root } = setup({ initialSettings: { managed: true, provider: 'custom', model: 'a' }, onListModels: async () => { throw new Error('offline') } })
    root.querySelector<HTMLButtonElement>('[data-t-title="settings"]')!.click()
    await new Promise((r) => setTimeout(r, 0))
    expect(root.querySelector<HTMLInputElement>('.ai-settings-model-input')!.hidden).toBe(true)
    expect(root.querySelector('.ai-model-status')!.textContent).toContain('offline')
  })
})

import { beforeEach, describe, expect, it, vi } from 'vitest'

const MODEL_KEY = 'MODELKEY-0123456789'

const h = vi.hoisted(() => ({
  toolCalls: [] as Array<{ name: string; input: unknown; resolve: (r: unknown) => void }>,
  persisted: [] as Array<{ role: string; text: string }>,
  streams: [] as Array<{ req: any; cb: any }>,
  disabledModes: [] as string[],
  viewImages: undefined as boolean | undefined,
  bridge: null as any,
}))

vi.mock('../web-src/app-shell/bridge', () => ({
  callDotNetTool: (name: string, input: unknown) => new Promise((resolve) => h.toolCalls.push({ name, input, resolve })),
  initBridge: (handlers: unknown) => { h.bridge = handlers },
  persistMessage: (role: string, text: string) => { h.persisted.push({ role, text }) },
  postMode: () => {},
  injectedDisabledModes: () => h.disabledModes,
  injectedApprovals: () => ({}),
  injectedSkills: () => [],
  injectedMemory: () => ({ enabled: false, topics: [] }),
  openMemoryFolder: () => {},
  postNewChatDivider: () => {},
  postTlsBypass: () => {},
  reloadWithNewSkills: () => {},
  injectedSkillServer: () => null,
  injectedApp: () => null,
  installSkill: async () => ({ ok: true, data: { apps: [] } }),
  uninstallSkill: async () => ({ ok: true, data: { apps: [] } }),
  removeSkill: async () => ({ ok: true, data: { apps: [] } }),
  openSkillFolder: async () => ({ ok: true, data: { name: 'x' } }),
  restoreSkill: async () => ({ ok: true, data: { name: 'x' } }),
  readLocalSkill: async () => ({ ok: true, data: { name: 'x', description: '', argumentHint: '', body: '', files: [] } }),
  listInstalledSkills: async () => ({ ok: true, data: { items: [] } }),
  pickSkillFolder: async () => ({ ok: true, data: null }),
  packSkill: async () => ({ ok: false, code: 'x', error: 'x' }),
  checkSkillZip: async () => ({ ok: false, code: 'x', error: 'x' }),
  markSkillPublished: async () => ({ ok: true, data: { name: '' } }),
  requestDocSettings: () => {},
  requestHistory: () => {},
  requestOfficeLanguage: () => {},
  requestPromptContext: () => {},
  requestOfficeTheme: () => {},
  requestPaneChrome: () => {},
  requestClosePane: () => {},
  saveDocSettings: () => {},
}))

vi.mock('../web-src/app-shell/settings', () => ({
  managedConnection: () => null,
  MAX_TOKENS: 8192,
  getSettings: () => ({
    ai: { provider: 'anthropic', providers: { anthropic: { apiKey: MODEL_KEY, model: 'claude-sonnet-5', viewImages: h.viewImages } } },
    skipTlsVerify: false, theme: 'light', lang: 'en', reasoningEffort: 'default', developerTools: true,
  }),
  setSettings: () => {},
  makeTransport: () => ({
    stream: (req: unknown, cb: unknown) => {
      h.streams.push({ req, cb })
      return { cancel() {} }
    },
  }),
}))

import { AgentLoop } from '@officeai/agent-core'
import { startAddIn } from '../web-src/app-shell/bootstrap'

const flush = () => new Promise((r) => setTimeout(r, 0))

function boot(extra: Record<string, unknown> = {}) {
  document.body.innerHTML = '<div id="root"></div>'
  h.toolCalls.length = 0
  h.persisted.length = 0
  h.streams.length = 0
  startAddIn({
    tools: [{ name: 'read_doc', description: 'reads', inputSchema: { type: 'object', properties: { text: { type: 'string' } } } }] as any,
    toolDisplay: { read_doc: { label: { en: 'Read', he: 'Read' }, description: { en: 'reads', he: 'reads' } } },
    systemPrompt: 'sys',
    starters: [],
    readOnlyTools: ['read_doc'],
    ...extra,
  })
  const root = document.getElementById('root')!
  const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
  const send = (text: string) => {
    textarea.value = text
    textarea.dispatchEvent(new Event('input', { bubbles: true }))
    textarea.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }))
  }
  return { root, send }
}

const finishCall = (output: string) => h.toolCalls.at(-1)!.resolve({ output, isError: false, summary: 'read_doc' })
const lastMessages = () => JSON.stringify(h.streams.at(-1)!.req.messages)

describe('direct tool call in the app shell', () => {
  beforeEach(() => { vi.restoreAllMocks(); h.disabledModes = [] })

  it('refuses Continue while a direct call runs, and the call still reaches the model afterwards', async () => {
    const { root, send } = boot()
    send('hello')
    await flush()
    h.streams[0]!.cb.onDelta('partial')
    h.streams[0]!.cb.onStopReason('max_tokens')
    h.streams[0]!.cb.onDone()
    await flush()
    const continueBtn = root.querySelector<HTMLButtonElement>('.ai-notice-action')!

    send('!read_doc({})')
    continueBtn.click()
    await flush()
    expect(h.streams.length).toBe(1)

    finishCall('DIRECT-RESULT')
    await flush()
    send('what did the tool return?')
    await flush()
    expect(lastMessages()).toContain('DIRECT-RESULT')
  })

  it('drops a direct call that finishes after New chat, and lets the next one run', async () => {
    const { root, send } = boot()
    send('!read_doc({})')
    root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!.click()
    finishCall('OLD-CONVERSATION-RESULT')
    await flush()
    send('fresh question')
    await flush()
    expect(h.streams.at(-1)!.req.messages).toHaveLength(1)
    expect(h.persisted.filter((m) => m.role === 'assistant')).toEqual([])
    h.streams.at(-1)!.cb.onDelta('ok')
    h.streams.at(-1)!.cb.onDone()
    await flush()

    send('!read_doc({})')
    expect(h.toolCalls).toHaveLength(2)
  })

  it('stores the typed arguments as typed, and redacts only the model key from the typed line', async () => {
    const { send } = boot()
    send(`!read_doc({"text":"sk-ABCDEFGHIJKLMNOPQRSTUVWX ${MODEL_KEY}"})`)
    finishCall('ok')
    await flush()
    send('another message')
    await flush()
    const messages = h.streams.at(-1)!.req.messages
    expect(messages[0].text).toContain('[REDACTED_API_KEY]')
    expect(messages[0].text).not.toContain(MODEL_KEY)
    expect(messages[1].toolCalls[0].input.text).toBe(`sk-ABCDEFGHIJKLMNOPQRSTUVWX ${MODEL_KEY}`)
  })

  it('prints the result of a direct call in the chat', async () => {
    const { send, root } = boot()
    send('!read_doc({})')
    finishCall('DIRECT-RESULT')
    await flush()
    const reply = root.querySelector('.ai-msg-assistant')!
    expect(reply.textContent).toContain('read_doc')
    expect(reply.textContent).toContain('DIRECT-RESULT')
    expect(root.querySelector('.ai-msg-user .direct-tok')!.textContent).toBe('!read_doc')
  })

  it('saves a reply after the typed line, so the call survives a reload', async () => {
    const { send } = boot()
    send('!read_doc({})')
    finishCall('DIRECT-RESULT')
    await flush()
    expect(h.persisted).toEqual([
      { role: 'user', text: '!read_doc({})' },
      { role: 'assistant', text: 'read_doc: DIRECT-RESULT' },
    ])
    const loop = new AgentLoop({ transport: { stream: () => ({ cancel() {} }) } as any, toolset: { tools: [], executeTool: async () => ({ output: '', isError: false, summary: '' }) } as any })
    loop.restore(h.persisted as any)
    expect(JSON.stringify(loop.messages)).toContain('!read_doc')
  })
  it('does not run a message queued behind a direct call in the chat opened by New chat', async () => {
    const { root, send } = boot()
    send('!read_doc({})')
    send('queued behind the call')
    root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!.click()
    finishCall('OLD')
    await flush()
    send('fresh question')
    await flush()
    h.streams.at(-1)!.cb.onDelta('ok')
    h.streams.at(-1)!.cb.onDone()
    await flush()
    expect(h.streams).toHaveLength(1)
    expect(JSON.stringify(h.streams[0]!.req.messages)).not.toContain('queued behind the call')
  })
})

describe('an Outlook item window', () => {
  it('tells the model about the draft the pane belongs to, even before its first save', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({
      hasSelection: true, app: 'outlook', itemKind: 'mail', entryId: '',
      subject: 'Budget for Q3', to: 'dana@example.com', cc: '', bcc: '', bodyPreview: 'Hi Dana,',
    })
    send('make it shorter')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('This chat belongs to the email the user is writing')
    expect(sent).toContain('Budget for Q3')
    expect(sent).toContain('dana@example.com')
    expect(sent).not.toContain('message_id')
  })

  it('says when the user only attends the meeting', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({
      hasSelection: true, app: 'outlook', itemKind: 'appointment', entryId: 'E1', subject: 'Sync',
      start: '2026-12-01T10:00', end: '2026-12-01T10:30', isMeeting: true, isOrganizer: false,
      requiredAttendees: 'Dana', optionalAttendees: 'Noa',
    })
    send('move it')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('Optional attendees: Noa')
    expect(sent).toContain('cannot change it')
    expect(sent).toContain('event_id (Outlook EntryID) is E1')
  })
})

describe('the Outlook calendar view', () => {
  it('gives the selected appointment, with its event_id', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({
      hasSelection: true, app: 'outlook', itemKind: 'calendarEvent', entryId: 'E7', subject: 'Design review',
      location: 'Room 4', start: '2026-12-07 10:00', end: '2026-12-07 11:00', allDay: false,
    })
    send('who is invited?')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('selected the appointment \\"Design review')
    expect(sent).toContain('event_id (Outlook EntryID) is E7')
    expect(sent).not.toContain('edit_current_body')
  })

  it('gives the dates on screen and the visible calendars when nothing is selected', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({
      hasSelection: true, app: 'outlook', itemKind: 'calendarView', viewMode: 'Week',
      firstDate: '2026-12-06', lastDate: '2026-12-12', calendars: ['Calendar', 'Team'],
    })
    send('what is on this week?')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('showing 2026-12-06 to 2026-12-12')
    expect(sent).toContain('Visible calendars: Calendar, Team')
    expect(sent).toContain('No appointment is selected')
  })
})

describe('the Outlook calendar view: what "this week" means', () => {
  const view = { hasSelection: true, app: 'outlook', itemKind: 'calendarView', calendars: ['Calendar'] }

  it('a week on screen is this week, even when it is not the current week', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({ ...view, viewMode: 'Week', firstDate: '2026-08-24', lastDate: '2026-08-30', selectedDate: '2026-08-26' })
    send('find a slot this week')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('mean the dates on screen, even when they are not the current week')
    expect(sent).toContain('always mean the real dates')
    expect(sent).toContain('Say which dates you used')
    expect(sent).not.toContain('several weeks')
  })

  it('the month view: this week is the week of the selected day', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({ ...view, viewMode: 'Month', firstDate: '2026-11-29', lastDate: '2027-01-09', selectedDate: '2026-12-17' })
    send('what is on this week?')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('the week of the selected day (2026-12-17)')
    expect(sent).not.toContain('mean the dates on screen')
    expect(sent).toContain('always mean the real dates')
  })

  it('the month view with no selected day: the current week', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({ ...view, viewMode: 'Month', firstDate: '2026-11-29', lastDate: '2027-01-09' })
    send('what is on this week?')
    await flush()
    expect(lastMessages()).toContain('or the current week when no day is selected')
  })

  it('no dates known: this week is the current week, not the screen', async () => {
    const { send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({ ...view, viewMode: 'Week' })
    send('what is on this week?')
    await flush()
    const sent = lastMessages()
    expect(sent).toContain('means the current week')
    expect(sent).not.toContain('mean the dates on screen')
  })
})

describe('dismissing the selection pill (#82)', () => {
  const text = { hasSelection: true, preview: 'SELECTED', fullText: 'SELECTED-PARAGRAPH-TEXT' }

  it('stops sending the selection after the x, and sends it again after the next selection change', async () => {
    const { root, send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged(text)
    root.querySelector<HTMLButtonElement>('#scopeHintX')!.click()
    send('first')
    await flush()
    expect(lastMessages()).not.toContain('SELECTED-PARAGRAPH-TEXT')
    h.streams.at(-1)!.cb.onDelta('ok')
    h.streams.at(-1)!.cb.onDone()
    await flush()

    h.bridge.onSelectionChanged(text)
    send('second')
    await flush()
    expect(lastMessages()).toContain('SELECTED-PARAGRAPH-TEXT')
  })
})

describe('editing modes switched off by policy.json', () => {
  beforeEach(() => { h.disabledModes = [] })

  const items = (root: HTMLElement) => [...root.querySelectorAll<HTMLElement>('.ai-mode-menu-item')]
  const grayed = (root: HTMLElement) => items(root).filter((el) => el.classList.contains('disabled')).map((el) => el.dataset.mode)

  it('shows a disabled mode grayed out, cannot select it, and still offers the tools of the current mode', async () => {
    h.disabledModes = ['fullAutonomy']
    const { root, send } = boot()
    expect(items(root).map((el) => el.dataset.mode)).toEqual(['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy'])
    expect(grayed(root)).toEqual(['fullAutonomy'])
    const full = items(root).find((el) => el.dataset.mode === 'fullAutonomy')!
    expect(full.getAttribute('aria-disabled')).toBe('true')
    full.click()
    expect(root.querySelector('.ai-mode-btn')!.getAttribute('data-editing-mode')).toBe('trackChanges')
    send('hello')
    await flush()
    expect(h.streams[0]!.req.tools.map((t: { name: string }) => t.name)).toEqual(['read_doc'])
  })

  it('adds the host prompt context (Outlook: the work week) to the system prompt once it arrives', async () => {
    const { send } = boot()
    send('first')
    await flush()
    expect(h.streams[0]!.req.system).not.toContain('Work days')
    h.streams[0]!.cb.onDelta('ok')
    h.streams[0]!.cb.onDone()
    await flush()

    h.bridge.onPromptContextLoaded("Work days from the user's mailbox: Sunday, Monday.")
    send('second')
    await flush()
    expect(h.streams.at(-1)!.req.system).toContain("Work days from the user's mailbox: Sunday, Monday.")
  })

  it('with every mode disabled, grays them all, hides the menu, says why and offers no tools', async () => {
    h.disabledModes = ['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy']
    const { root, send } = boot()
    expect(grayed(root)).toEqual(['readOnly', 'commentOnly', 'trackChanges', 'fullAutonomy'])
    expect(root.querySelector<HTMLButtonElement>('.ai-mode-btn')!.hidden).toBe(true)
    expect(root.textContent).toContain('turned off every editing mode')
    send('hello')
    await flush()
    expect(h.streams[0]!.req.tools ?? []).toEqual([])
  })
})

describe('an Excel chart or shape selected instead of cells (#126)', () => {
  const chart = { hasSelection: true, app: 'excel', selKind: 'objects', sheet: 'Data', objects: [{ name: 'SalesChart', type: 'chart' }] }

  it('tells the model the object and its name, and shows it in the pill', async () => {
    const { root, send } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged(chart)
    expect(root.querySelector('#scopeHintLabel')!.textContent).toContain('SalesChart')
    send('make it blue')
    await flush()
    expect(lastMessages()).toContain('chart \\"SalesChart\\" on Data')
    expect(lastMessages()).toContain('edit_chart')
  })

  it('says "2 charts" for two charts and "2 shapes" for a chart and a shape', () => {
    const { root } = boot({ useSelectionContext: true })
    h.bridge.onSelectionChanged({ ...chart, objects: [{ name: 'A', type: 'chart' }, { name: 'B', type: 'chart' }] })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toContain('2 charts')
    h.bridge.onSelectionChanged({ ...chart, objects: [{ name: 'A', type: 'chart' }, { name: 'B', type: 'shape' }] })
    expect(root.querySelector('#scopeHintLabel')!.textContent).toContain('2 shapes')
  })
})

describe('Retry after a failed run', () => {
  beforeEach(() => { vi.restoreAllMocks(); h.disabledModes = [] })
  const retryButton = (root: HTMLElement) => root.querySelector<HTMLButtonElement>('.ai-msg-error .ai-notice-action')

  it('replays the failed request, and the model sees it once', async () => {
    const { root, send } = boot()
    send('summarize section 1')
    await flush()
    h.streams[0]!.cb.onError('The model did not respond in time')
    await flush()
    retryButton(root)!.click()
    await flush()
    expect(h.streams).toHaveLength(2)
    expect(h.streams[1]!.req.messages).toHaveLength(1)
    expect(JSON.stringify(h.streams[1]!.req.messages)).toContain('summarize section 1')
  })

  it('does not offer Retry once a tool changed the document in the failed run', async () => {
    const { root, send } = boot()
    send('fix the title')
    await flush()
    h.streams[0]!.cb.onToolCall({ id: 't1', name: 'read_doc', input: {} })
    h.streams[0]!.cb.onStopReason?.('tool_use')
    h.streams[0]!.cb.onDone()
    await flush()
    h.toolCalls.at(-1)!.resolve({ output: 'ok', isError: false, summary: 'read_doc', mutated: true })
    await flush()
    h.streams[1]!.cb.onError('boom')
    await flush()
    expect(root.querySelector('.ai-msg-error')).not.toBeNull()
    expect(retryButton(root)).toBeNull()
  })

  it('retries the request that failed, not a later one', async () => {
    const { root, send } = boot()
    send('first request')
    await flush()
    send('second request') // queued behind the running one
    h.streams[0]!.cb.onError('boom')
    await flush()
    expect(h.streams).toHaveLength(2) // the queued message started its own run
    h.streams[1]!.cb.onDelta('done')
    h.streams[1]!.cb.onDone()
    await flush()
    retryButton(root)!.click()
    await flush()
    const sent = JSON.stringify(h.streams.at(-1)!.req.messages)
    expect(sent.lastIndexOf('first request')).toBeGreaterThan(sent.lastIndexOf('second request'))
  })
})

describe('tools that only return a picture', () => {
  it.each([[undefined, ['read_doc', 'view_slide']], [false, ['read_doc']]])('with viewImages %s the model is offered %j', async (viewImages, offered) => {
    h.viewImages = viewImages
    const tool = (name: string) => ({ name, description: name, inputSchema: { type: 'object', properties: {} } })
    const { send } = boot({ tools: [tool('read_doc'), tool('view_slide')], readOnlyTools: ['read_doc', 'view_slide'], pictureTools: ['view_slide'] })
    send('hello')
    await flush()
    expect(h.streams[0]!.req.tools.map((t: { name: string }) => t.name)).toEqual(offered)
    h.viewImages = undefined
  })
})

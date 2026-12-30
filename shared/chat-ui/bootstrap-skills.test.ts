import { beforeEach, describe, expect, it, vi } from 'vitest'

const h = vi.hoisted(() => ({
  toolCalls: [] as Array<{ name: string; input: unknown; resolve: (r: unknown) => void }>,
  persisted: [] as Array<{ role: string; text: string }>,
  streams: [] as Array<{ req: any; cb: any }>,
  skills: [] as unknown[],
  approvals: {} as Record<string, string[]>,
  bridge: null as any,
  hostCalls: [] as string[],
  pdfCalls: [] as Array<{ skill: string; path: string }>,
  skillServer: null as null | { url: string; allowUpload: boolean },
}))

vi.mock('../web-src/app-shell/bridge', () => ({
  callDotNetTool: (name: string, input: unknown) => new Promise((resolve) => h.toolCalls.push({ name, input, resolve })),
  initBridge: (handlers: unknown) => { h.bridge = handlers },
  persistMessage: (role: string, text: string) => { h.persisted.push({ role, text }) },
  postMode: () => {},
  injectedDisabledModes: () => [],
  injectedApprovals: () => h.approvals,
  injectedSkills: () => h.skills,
  postNewChatDivider: () => { h.hostCalls.push('new-chat-divider') },
  postTlsBypass: () => {},
  reloadWithNewSkills: () => { h.hostCalls.push('reload-with-new-skills') },
  injectedSkillServer: () => h.skillServer,
  readSkillPdf: async (skill: string, path: string) => { h.pdfCalls.push({ skill, path }); return { ok: false, code: 'bad_file', error: `refused ${path}` } },
  injectedApp: () => 'Word',
  installSkill: async (s: { apps: string[] }) => { h.hostCalls.push('skill-install'); return { ok: true, data: { apps: s.apps } } },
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
  requestOfficeTheme: () => {},
  requestPaneChrome: () => {},
  requestClosePane: () => {},
  requestPromptContext: () => {},
  saveDocSettings: () => {},
}))

vi.mock('../web-src/app-shell/settings', () => ({
  MAX_TOKENS: 8192,
  getSettings: () => ({
    ai: { provider: 'anthropic', providers: { anthropic: { apiKey: 'k', model: 'claude-sonnet-5' } } },
    skipTlsVerify: false, theme: 'light', lang: 'en', reasoningEffort: 'default', developerTools: false,
  }),
  setSettings: () => {},
  makeTransport: () => ({
    stream: (req: unknown, cb: unknown) => {
      h.streams.push({ req, cb })
      return { cancel() {} }
    },
  }),
}))

import { startAddIn } from '../web-src/app-shell/bootstrap'

const flush = () => new Promise((r) => setTimeout(r, 0))

const REPORT = {
  name: 'report', description: 'Writes the weekly report', argumentHint: '[week]', dir: 'C:\\skills\\report',
  body: 'Report steps.', files: ['references/style.md'], modelInvocable: true, userInvocable: true, source: 'machine',
}

function boot() {
  document.body.innerHTML = '<div id="root"></div>'
  h.toolCalls.length = 0
  h.persisted.length = 0
  h.streams.length = 0
  h.hostCalls.length = 0
  const shell = startAddIn({
    tools: [
      { name: 'read_doc', description: 'reads', inputSchema: { type: 'object' } },
      { name: 'edit_doc', description: 'edits', inputSchema: { type: 'object' } },
    ] as any,
    toolDisplay: {
      read_doc: { label: { en: 'Read', he: 'Read' }, description: { en: 'reads', he: 'reads' } },
      edit_doc: { label: { en: 'Edit', he: 'Edit' }, description: { en: 'edits', he: 'edits' } },
    },
    systemPrompt: 'sys',
    starters: [],
    readOnlyTools: ['read_doc'],
  })
  const root = document.getElementById('root')!
  const textarea = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
  const send = (text: string) => {
    textarea.value = text
    textarea.dispatchEvent(new Event('input', { bubbles: true }))
    textarea.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }))
  }
  const reply = async (text = 'ok') => {
    h.streams.at(-1)!.cb.onDelta(text)
    h.streams.at(-1)!.cb.onDone()
    await flush()
  }
  return { root, send, reply, shell }
}

const userTexts = () => h.streams.at(-1)!.req.messages.filter((m: any) => m.role === 'user').map((m: any) => m.text as string)
const toolNames = () => h.streams.at(-1)!.req.tools.map((t: { name: string }) => t.name)

describe('a skill change takes effect in a new chat', () => {
  beforeEach(() => { h.skills = [REPORT]; h.approvals = {}; h.skillServer = null })
  const newChat = (root: HTMLElement) => root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!.click()
  const banner = (root: HTMLElement) => root.querySelector<HTMLElement>('#skillsBanner')!

  it('every new chat asks the host to reload, which it does only if the skill folders changed (hand edits too)', () => {
    const { root } = boot()
    newChat(root)
    expect(h.hostCalls).toEqual(['new-chat-divider', 'reload-with-new-skills'])
  })

  it('shows the banner, and the next new chat reloads after the divider', () => {
    const { root, shell } = boot()
    expect(banner(root).hidden).toBe(true)
    shell.skillsChanged()
    expect(banner(root).hidden).toBe(false)
    expect(banner(root).textContent).toContain('Start a new chat (+)')
    newChat(root)
    // The host handles messages in order, so the reloaded page opens on the new, empty chat.
    expect(h.hostCalls).toEqual(['new-chat-divider', 'reload-with-new-skills'])
    // If the host finds nothing changed (installed, then removed), it doesn't reload, so the banner must go by itself.
    expect(banner(root).hidden).toBe(true)
  })

  it('grays out the message box, Send and New chat while the host reloads with changed skills, and frees them if it fails', () => {
    const { root } = boot()
    const box = root.querySelector<HTMLTextAreaElement>('.ai-textarea')!
    const sendBtn = root.querySelector<HTMLButtonElement>('.ai-send-btn')!
    const plus = root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!
    h.bridge.onSkillsReloading(true)
    expect([box.disabled, sendBtn.disabled, plus.disabled]).toEqual([true, true, true])
    expect(box.placeholder).toBe('Loading your skills…')
    h.bridge.onSkillsReloading(false)
    expect([box.disabled, sendBtn.disabled, plus.disabled]).toEqual([false, false, false])
    expect(box.placeholder).toBe('Ask OpenDocs to edit this document...')
  })

  it('closing the banner only hides it: the next new chat still loads the change, and a later change shows it again', () => {
    const { root, shell } = boot()
    shell.skillsChanged()
    banner(root).querySelector<HTMLButtonElement>('.ai-banner-x')!.click()
    expect(banner(root).hidden).toBe(true)
    shell.skillsChanged()
    expect(banner(root).hidden).toBe(false)
    banner(root).querySelector<HTMLButtonElement>('.ai-banner-x')!.click()
    newChat(root)
    expect(h.hostCalls).toEqual(['new-chat-divider', 'reload-with-new-skills'])
  })

  it('never interrupts a running reply: the change waits for the user\'s new chat', async () => {
    const { root, shell, send } = boot()
    send('hello')
    await flush()
    shell.skillsChanged()
    expect(h.hostCalls).toEqual([])
    newChat(root)
    expect(h.hostCalls).toEqual(['new-chat-divider', 'reload-with-new-skills'])
  })
})

describe('skills in the app shell', () => {
  beforeEach(() => { h.skills = [REPORT]; h.approvals = {} })

  it('sends the skill for a typed /name, but shows and saves what was typed', async () => {
    const { root, send } = boot()
    send('/report week 12')
    await flush()
    expect(userTexts()[0]).toMatch(/^Base directory for this skill: C:\\skills\\report\n\nReport steps\./)
    expect(userTexts()[0]).toContain('ARGUMENTS: week 12')
    expect(h.persisted[0]).toEqual({ role: 'user', text: '/report week 12' })
    expect(root.querySelector('.ai-msg-user, .ai-user')?.textContent ?? root.textContent).toContain('/report week 12')
  })

  it('sends a re-invocation note the second time', async () => {
    const { send, reply } = boot()
    send('/report week 12')
    await flush()
    await reply()
    send('/report week 13')
    await flush()
    expect(userTexts()[1]).toBe('(Re-invocation of /report: the skill instructions were previously loaded; the arguments below are new.)\n\nARGUMENTS: week 13')
  })

  it('expands saved /name lines again when a chat is restored', async () => {
    const { send } = boot()
    h.bridge.onHistoryLoaded([
      { role: 'user', text: '/report week 12' },
      { role: 'assistant', text: 'done' },
      { role: 'user', text: '/report week 13' },
      { role: 'assistant', text: 'done again' },
    ])
    send('thanks')
    await flush()
    const texts = userTexts()
    expect(texts[0]).toContain('Base directory for this skill: C:\\skills\\report')
    expect(texts[1]).toContain('(Re-invocation of /report')
    expect(texts[2]).toBe('thanks')
  })

  it('lists the skill in the system prompt and answers load_skill without the app or an Approve', async () => {
    h.approvals = { '*': ['trackChanges'] }
    const { root, send } = boot()
    send('write the weekly report')
    await flush()
    expect(h.streams[0]!.req.system).toContain('- report: Writes the weekly report')
    expect(toolNames()).toEqual(['read_doc', 'edit_doc', 'load_skill', 'read_skill_file'])
    h.streams[0]!.cb.onToolCall({ id: 't1', name: 'load_skill', input: { name: 'report' } })
    h.streams[0]!.cb.onDone()
    await flush()
    expect(root.querySelector('.ai-confirm-card, [data-confirm]')).toBeNull()
    expect(h.toolCalls).toEqual([])
    const results = h.streams.at(-1)!.req.messages.filter((m: any) => m.role === 'tool')
    expect(results[0].results[0].output).toContain('Base directory for this skill: C:\\skills\\report')
    expect(results[0].results[0].output).toContain('- references/style.md')
  })

  it('offers save_skill only when the app has create-skill, and not in Read only', async () => {
    const { send } = boot()
    send('hi')
    await flush()
    expect(toolNames()).not.toContain('save_skill')
    h.skills = [REPORT, { ...REPORT, name: 'create-skill', dir: 'C:\\skills\\create-skill', files: [] }]
    const b = boot()
    b.send('hi')
    await flush()
    expect(toolNames()).toContain('save_skill')
    await b.reply()
    b.root.querySelector<HTMLElement>('.ai-mode-menu-item[data-mode="readOnly"]')!.click()
    b.send('again')
    await flush()
    expect(toolNames()).not.toContain('save_skill')
  })

  it('sends read_skill_file to the app, also in Read only', async () => {
    const { root, send } = boot()
    root.querySelector<HTMLElement>('.ai-mode-menu-item[data-mode="readOnly"]')!.click()
    send('read the style guide')
    await flush()
    expect(toolNames()).toEqual(['read_doc', 'load_skill', 'read_skill_file'])
    h.streams[0]!.cb.onToolCall({ id: 't1', name: 'read_skill_file', input: { skill: 'report', path: 'references/style.md' } })
    h.streams[0]!.cb.onDone()
    await flush()
    expect(h.toolCalls.map((c) => c.name)).toEqual(['read_skill_file'])
  })

  it('reads a skill .pdf in the page (never in the app), and any other file in the app', async () => {
    h.pdfCalls = []
    const { send } = boot()
    send('read the policy')
    await flush()
    h.streams[0]!.cb.onToolCall({ id: 't1', name: 'read_skill_file', input: { skill: 'report', path: 'refs/Policy.PDF ' } })
    h.streams[0]!.cb.onDone()
    await flush()
    expect(h.toolCalls).toEqual([])
    expect(h.pdfCalls).toEqual([{ skill: 'report', path: 'refs/Policy.PDF' }])
    const results = h.streams.at(-1)!.req.messages.filter((m: any) => m.role === 'tool')
    expect(results[0].results[0].output).toBe('refused refs/Policy.PDF')
    expect(results[0].results[0].isError).toBe(true)
  })

  it('without skills, the tools and prompt are what the app configured and /text is sent as typed', async () => {
    h.skills = []
    const { send } = boot()
    send('/report week 12')
    await flush()
    expect(toolNames()).toEqual(['read_doc', 'edit_doc'])
    expect(h.streams[0]!.req.system).not.toContain('Skills:')
    expect(userTexts()[0]).toBe('/report week 12')
  })
})

describe('the Marketplace in the app shell', () => {
  beforeEach(() => { h.skills = []; h.approvals = {} })

  it('has the Skills button without a skill server, with only the Installed tab', () => {
    h.skillServer = null
    const { root } = boot()
    root.querySelector<HTMLElement>('[data-t-title="marketplace"]')!.click()
    const tabs = [...root.querySelectorAll<HTMLElement>('.mk-tab')].map((b) => b.dataset.tab)
    expect(tabs).toEqual(['installed'])
  })

  it('installing from the marketplace shows the banner, and the next new chat reloads with it', async () => {
    h.skillServer = { url: 'https://skills.example', allowUpload: false }
    const item = { id: 'a1', name: 'recap', description: 'Recaps', apps: ['Word'], categories: [], tags: [], downloads: 0, createdAt: new Date().toISOString(), uploader: null }
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/archive')
        ? new Response(new Uint8Array([1]), { headers: { 'X-Skill-Sha256': 'abc' } })
        : new Response(JSON.stringify(url.includes('/categories') ? [] : { total: 1, items: [item] })))
    vi.stubGlobal('fetch', fetchMock)
    try {
      const { root } = boot()
      root.querySelector<HTMLButtonElement>('[data-t-title="marketplace"]')!.click()
      for (let i = 0; i < 5; i++) await flush()
      root.querySelector<HTMLButtonElement>('[data-install="a1"]')!.click()
      for (let i = 0; i < 5; i++) await flush()
      expect(h.hostCalls).toEqual(['skill-install'])
      root.querySelector<HTMLButtonElement>('[data-t-title="conversation"]')!.click()
      expect(root.querySelector<HTMLElement>('#skillsBanner')!.hidden).toBe(false)
      root.querySelector<HTMLButtonElement>('[data-t-title="newChat"]')!.click()
      expect(h.hostCalls).toEqual(['skill-install', 'new-chat-divider', 'reload-with-new-skills'])
    } finally {
      vi.unstubAllGlobals()
    }
  })
})

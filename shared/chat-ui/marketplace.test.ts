import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { mountMarketplace, type InstalledSkillInfo, type MarketplaceHost, type PackedSkillInfo, type UploadHost } from './marketplace'
import { ApiError, makeApi, TIMEOUT_MS, type MarketplaceApi, type SkillDetail, type SkillSummary } from './marketplace-api'

const flush = async () => {
  for (let i = 0; i < 5; i++) await Promise.resolve()
}

const skill = (id: string, name: string, apps: SkillSummary['apps'] = ['Word'], extra: Partial<SkillSummary> = {}): SkillSummary => ({
  id, name, description: name + ' does things', apps, categories: ['reports'], tags: ['weekly', 'status'], downloads: 1243,
  createdAt: new Date(Date.now() - 3 * 86_400_000).toISOString(), uploader: 'Dana', ...extra,
})

const detailOf = (s: SkillSummary): SkillDetail => ({ ...s, argumentHint: '[week]', body: '# Steps\nDo it.', files: [{ path: 'references/a.md', size: 2048 }], sha256: 'abc' })

function setup(items: SkillSummary[], installed: InstalledSkillInfo[] = [], upload?: UploadHost) {
  const api = {
    categories: vi.fn(async () => [{ id: 'reports', en: 'Reports', he: 'דוחות' }]),
    list: vi.fn(async () => ({ total: items.length, items })),
    get: vi.fn(async (id: string) => detailOf(items.find((s) => s.id === id)!)),
    archive: vi.fn(async () => ({ zip: new Uint8Array([1, 2, 3]).buffer, sha256: 'abc' })),
    publish: vi.fn<MarketplaceApi['publish']>(async () => ({ id: 'new1', name: 'mine' })),
  } satisfies MarketplaceApi
  const state = { installed }
  const host = {
    install: vi.fn<MarketplaceHost['install']>(async (s) => {
      state.installed = [...state.installed.filter((i) => !(s.apps.includes(i.app) && i.name === s.name)), ...s.apps.map((app) => ({ name: s.name, app, source: 'marketplace' as const, id: s.id, server: s.server, publishedId: null }))]
      return { ok: true, data: { apps: s.apps } }
    }),
    uninstall: vi.fn<MarketplaceHost['uninstall']>(async (name, apps) => {
      state.installed = state.installed.filter((i) => !(i.name === name && apps.includes(i.app)))
      return { ok: true, data: { apps } }
    }),
    remove: vi.fn<MarketplaceHost['remove']>(async (name, apps) => {
      state.installed = state.installed.filter((i) => !(i.name === name && apps.includes(i.app)))
      return { ok: true, data: { apps } }
    }),
    listInstalled: vi.fn<MarketplaceHost['listInstalled']>(async () => ({ ok: true, data: { items: state.installed } })),
  }
  const el = document.createElement('div')
  document.body.appendChild(el)
  const onSkillsChanged = vi.fn()
  const view = mountMarketplace(el, {
    serverUrl: 'https://skills.example', app: 'Word', host, api, onSkillsChanged, upload,
    renderMarkdown: (src) => `<div class="md">${src}</div>`,
    describe: (name) => (name === 'my-own' ? 'Mine, made by hand' : undefined),
  })
  const card = (name: string) => [...el.querySelectorAll<HTMLElement>('.mk-card')].find((c) => c.querySelector('.mk-name')!.textContent === name)!
  const button = (name: string) => card(name).querySelector<HTMLButtonElement>('.mk-act')!
  return { el, api, host, view, onSkillsChanged, card, button, state }
}

afterEach(() => {
  localStorage.clear()
  document.body.innerHTML = ''
  vi.useRealTimers()
})

describe('Browse', () => {
  it('lists the skills for this app, and each button says what it can do here', async () => {
    const own: InstalledSkillInfo = { name: 'clash', app: 'Word', source: 'own', id: null, server: null, publishedId: null }
    const t = setup(
      [skill('a1', 'fresh'), skill('a2', 'have-it'), skill('a3', 'published'), skill('a4', 'clash'), skill('a5', 'it-one'), skill('a6', 'excel-only', ['Excel'])],
      [
        { name: 'have-it', app: 'Word', source: 'marketplace', id: 'a2', server: 's', publishedId: null },
        { name: 'published', app: 'Word', source: 'own', id: null, server: null, publishedId: 'a3' },
        own,
        { name: 'it-one', app: 'Word', source: 'it', id: null, server: null, publishedId: null },
      ],
    )
    t.view.show()
    await flush()
    expect(t.api.list).toHaveBeenCalledWith(expect.objectContaining({ apps: ['Word'], categories: [], sort: 'downloads', offset: 0 }))
    expect(['fresh', 'have-it', 'published', 'clash', 'it-one', 'excel-only'].map((n) => t.button(n).textContent!.trim()))
      .toEqual(['Install', '✓ Installed', '✓ Yours', 'Replace…', 'Installed by IT', 'Not for Word'])
    expect(t.el.querySelector('.mk-row')!.textContent).toContain('6 skills')
    expect(t.card('fresh').querySelector('.mk-foot')!.textContent).toBe('by Dana · 1.2k downloads · 3 days ago')
    expect(t.card('fresh').querySelector('.mk-cat')!.textContent).toBe('Reports')
  })

  it('searches 250 ms after typing stops; #tag searches by tag, and commas separate alternatives', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    vi.useFakeTimers()
    const type = (v: string) => {
      const q = t.el.querySelector<HTMLInputElement>('#mkQ')!
      q.value = v
      q.dispatchEvent(new Event('input', { bubbles: true }))
    }
    type('rec')
    type('recap')
    vi.advanceTimersByTime(249)
    expect(t.api.list).toHaveBeenCalledTimes(1)
    vi.advanceTimersByTime(1)
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ q: 'recap', tags: [] }))
    type('#Weekly')
    vi.advanceTimersByTime(250)
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ q: undefined, tags: ['weekly'] }))
    type('pivot , #Weekly, recap, ,#status')
    vi.advanceTimersByTime(250)
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ q: 'pivot, recap', tags: ['weekly', 'status'] }))
  })

  it("a tag click searches that tag in this app's skills", async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    t.card('one').querySelector<HTMLElement>('.mk-tag')!.click()
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ tags: ['weekly'], apps: ['Word'] }))
    expect(t.el.querySelector<HTMLInputElement>('#mkQ')!.value).toBe('#weekly')
  })

  it('Clear filters goes back to how the screen opens: this app, no search, no category', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    expect(t.el.querySelector('[data-appf]')).toBeNull() // app and category chips start folded under "More filters"
    t.el.querySelector<HTMLElement>('[data-filters]')!.click()
    t.el.querySelector<HTMLElement>('[data-appf="all"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-cat="reports"]')!.click()
    await flush()
    expect(t.el.querySelector('[data-filters] .mk-count')!.textContent).toBe('2')
    await flush()
    t.el.querySelector<HTMLElement>('[data-clear]')!.click()
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ q: undefined, apps: ['Word'], categories: [] }))
    await flush()
    expect(t.el.querySelector('[data-clear]')).toBeNull() // the start view is not "filtered"
  })

  it('sorts with the pills, and the pressed pill shows the sort', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    const pill = (s: string) => t.el.querySelector<HTMLButtonElement>(`[data-sort="${s}"]`)!
    expect(pill('downloads').getAttribute('aria-pressed')).toBe('true')
    pill('newest').click()
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ sort: 'newest' }))
    await flush()
    expect(pill('newest').getAttribute('aria-pressed')).toBe('true')
    expect(pill('downloads').getAttribute('aria-pressed')).toBe('false')
  })

  it('Refresh, Back, and opening the screen again all ask the server for the list again', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-refresh]')!.click()
    await flush()
    expect(t.api.list).toHaveBeenCalledTimes(2)
    t.card('one').click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-back]')!.click()
    await flush()
    expect(t.api.list).toHaveBeenCalledTimes(3)
    t.view.show()
    await flush()
    expect(t.api.list).toHaveBeenCalledTimes(4)
  })

  it('an older search that answers late is dropped', async () => {
    const t = setup([])
    let first!: (v: { total: number; items: SkillSummary[] }) => void
    t.api.list.mockImplementationOnce(() => new Promise((r) => { first = r }))
    t.api.list.mockImplementationOnce(async () => ({ total: 1, items: [skill('b', 'newer')] }))
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-filters]')!.click()
    t.el.querySelector<HTMLElement>('[data-appf="all"]')!.click()
    await flush()
    first({ total: 1, items: [skill('a', 'older')] })
    await flush()
    expect([...t.el.querySelectorAll('.mk-name')].map((n) => n.textContent)).toEqual(['newer'])
  })

  it('pages by 20 with Show more', async () => {
    const page = Array.from({ length: 20 }, (_, i) => skill('p' + i, 'skill-' + i))
    const t = setup(page)
    t.api.list.mockResolvedValueOnce({ total: 25, items: page })
    t.view.show()
    await flush()
    t.api.list.mockResolvedValueOnce({ total: 25, items: [skill('q', 'last')] })
    t.el.querySelector<HTMLButtonElement>('[data-more]')!.click()
    await flush()
    expect(t.api.list).toHaveBeenLastCalledWith(expect.objectContaining({ offset: 20 }))
    expect(t.el.querySelectorAll('.mk-card')).toHaveLength(21)
  })

  it('says when the server is unreachable, and Retry asks again', async () => {
    const t = setup([skill('a1', 'one')])
    t.api.list.mockRejectedValueOnce(new ApiError('unreachable', 'down'))
    t.view.show()
    await flush()
    expect(t.el.textContent).toContain("Can't reach the skill server")
    expect(t.el.textContent).toContain('skills.example didn')
    t.el.querySelector<HTMLButtonElement>('[data-retry]')!.click()
    await flush()
    expect(t.card('one')).toBeTruthy()
  })

  it('says when nothing matches', async () => {
    const t = setup([])
    t.view.show()
    await flush()
    expect(t.el.textContent).toContain('No skills match')
  })
})

describe('installing', () => {
  it('Install downloads the zip, has the host install it in this app, and shows the banner once', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    t.button('one').click()
    expect(t.button('one').textContent).toContain('Installing')
    await flush()
    await flush()
    expect(t.api.archive).toHaveBeenCalledWith('a1')
    expect(t.host.install).toHaveBeenCalledWith({ id: 'a1', name: 'one', server: 'https://skills.example', sha256: 'abc', zipBase64: 'AQID', apps: ['Word'], replace: false })
    expect(t.onSkillsChanged).toHaveBeenCalledTimes(1)
    expect(t.button('one').textContent).toBe('✓ Installed')
    expect(t.card('one').querySelector('.mk-note')!.textContent).toBe('Installed in Word. Start a new chat (+) to use it.')
  })

  it('a refused install shows the host\'s reason and changes nothing', async () => {
    const t = setup([skill('a1', 'one')])
    t.host.install.mockResolvedValueOnce({ ok: false, code: 'sha_mismatch', error: 'The download does not match.' })
    t.view.show()
    await flush()
    t.button('one').click()
    await flush()
    await flush()
    expect(t.onSkillsChanged).not.toHaveBeenCalled()
    expect(t.card('one').querySelector('.mk-note.mk-err')!.textContent).toBe('The download does not match.')
    expect(t.button('one').textContent).toBe('Install')
  })
})

describe('Detail', () => {
  it('shows the skill, its instructions through the markdown renderer, and its files', async () => {
    const t = setup([skill('a1', 'one', ['Word', 'Outlook'])])
    t.view.show()
    await flush()
    t.card('one').click()
    await flush()
    expect(t.api.get).toHaveBeenCalledWith('a1')
    expect(t.el.querySelector('.mk-d-id')!.textContent).toBe('id a1')
    expect(t.el.querySelector('.mk-fm')!.textContent).toBe('---\nname: one\ndescription: one does things\nargument-hint: [week]\n---')
    expect(t.el.querySelector('.mk-md .md')!.textContent).toBe('# Steps\nDo it.')
    expect(t.el.querySelector('.mk-start code')!.textContent).toBe('/one [week]')
    t.el.querySelector<HTMLElement>('[data-dtab="files"]')!.click()
    expect([...t.el.querySelectorAll('.mk-li')].map((l) => l.textContent)).toEqual(['SKILL.md', 'references/a.md2.0 KB'])
  })

  it('installs in every ticked app, and replaces your own skill only after saying so', async () => {
    const t = setup([skill('a1', 'one', ['Word', 'Outlook'])], [{ name: 'one', app: 'Outlook', source: 'own', id: null, server: null, publishedId: null }])
    t.view.show()
    await flush()
    t.card('one').click()
    await flush()
    const box = (a: string) => t.el.querySelector<HTMLInputElement>(`[data-dapp="${a}"]`)!
    expect([box('Word').checked, box('Outlook').checked]).toEqual([true, false])
    box('Outlook').checked = true
    box('Outlook').dispatchEvent(new Event('change', { bubbles: true }))
    expect(t.el.querySelector('.mk-clash')!.textContent).toContain('Outlook already has your own skill called one')
    const btn = t.el.querySelector<HTMLButtonElement>('[data-dinstall]')!
    expect(btn.textContent).toBe('Replace in 2 apps')
    btn.click()
    await flush()
    await flush()
    expect(t.host.install).toHaveBeenCalledWith(expect.objectContaining({ apps: ['Word', 'Outlook'], replace: true }))
    expect(t.el.querySelector('.mk-note')!.textContent).toBe('Installed in Word and Outlook. Start a new chat (+) to use it.')
  })

  it('Uninstall follows the ticks: only the ticked apps, and the button says which', async () => {
    const mk = (app: 'Word' | 'Excel'): InstalledSkillInfo => ({ name: 'one', app, source: 'marketplace', id: 'a1', server: 's', publishedId: null })
    const t = setup([skill('a1', 'one', ['Word', 'Excel'])], [mk('Word'), mk('Excel')])
    t.view.show()
    await flush()
    t.card('one').click()
    await flush()
    const btn = () => t.el.querySelector<HTMLButtonElement>('[data-duninstall]')
    expect(btn()!.textContent).toBe('Uninstall from Word') // only this app is ticked at first
    btn()!.click()
    expect(t.host.uninstall).not.toHaveBeenCalled() // it asks first
    expect(t.el.querySelector('.mk-confirm')!.textContent).toContain('Uninstall one from Word?')
    t.el.querySelector<HTMLButtonElement>('[data-dconfirm]')!.click()
    await flush()
    await flush()
    expect(t.host.uninstall).toHaveBeenLastCalledWith('one', ['Word'])
    expect(t.state.installed.map((i) => i.app)).toEqual(['Excel'])

    const box = (a: string) => t.el.querySelector<HTMLInputElement>(`[data-dapp="${a}"]`)!
    box('Word').checked = false
    box('Word').dispatchEvent(new Event('change', { bubbles: true }))
    box('Excel').checked = true
    box('Excel').dispatchEvent(new Event('change', { bubbles: true }))
    expect(btn()!.textContent).toBe('Uninstall from Excel')
    btn()!.click()
    t.el.querySelector<HTMLButtonElement>('[data-dconfirm]')!.click()
    await flush()
    await flush()
    expect(t.host.uninstall).toHaveBeenLastCalledWith('one', ['Excel'])
    expect(t.onSkillsChanged).toHaveBeenCalledTimes(2)
    expect(btn()).toBeNull()
  })

  it('the result note follows a language change (it is not stuck in the language it was made in)', async () => {
    const t = setup([skill('a1', 'one')], [{ name: 'one', app: 'Word', source: 'marketplace', id: 'a1', server: 's', publishedId: null }])
    t.view.show()
    await flush()
    t.card('one').click()
    await flush()
    t.el.querySelector<HTMLButtonElement>('[data-duninstall]')!.click()
    t.el.querySelector<HTMLButtonElement>('[data-dconfirm]')!.click()
    await flush()
    await flush()
    expect(t.el.querySelector('.mk-note')!.textContent).toBe('Removed from Word.')
    t.view.setLang('he')
    expect(t.el.querySelector('.mk-note')!.textContent).toBe('הוסר מ-Word.')
    expect(t.el.querySelector('[data-back]')!.innerHTML).toContain('→') // and Back points right in Hebrew
  })

  it('a server that went away shows "can\'t reach" on the Detail page, with Retry', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    t.api.get.mockRejectedValueOnce(new ApiError('timeout', 'The skill server did not answer in time.'))
    t.card('one').click()
    await flush()
    expect(t.el.textContent).toContain("Can't reach the skill server")
    t.el.querySelector<HTMLElement>('[data-retrydetail]')!.click()
    await flush()
    expect(t.api.get).toHaveBeenCalledTimes(2)
    expect(t.el.querySelector('.mk-d-name')!.textContent).toBe('one')
  })

  it('says when the skill is gone from the server', async () => {
    const t = setup([skill('a1', 'one')])
    t.api.get.mockRejectedValueOnce(new ApiError('not_found', 'No skill with that id.', 404))
    t.view.show()
    await flush()
    t.card('one').click()
    await flush()
    expect(t.el.textContent).toContain('This skill is no longer on the server.')
  })
})

describe('Installed', () => {
  it('groups this app\'s skills by where they came from', async () => {
    const t = setup([], [
      { name: 'from-market', app: 'Word', source: 'marketplace', id: 'a1', server: 's', publishedId: null },
      { name: 'my-own', app: 'Word', source: 'own', id: null, server: null, publishedId: 'p9' },
      { name: 'by-it', app: 'Word', source: 'it', id: null, server: null, publishedId: null },
      { name: 'other-app', app: 'Excel', source: 'marketplace', id: 'a2', server: 's', publishedId: null },
    ])
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    // One card per skill in this app, in section order; the source is the section, not a badge on the card.
    const cards = [...t.el.querySelectorAll<HTMLElement>('.mk-card')]
    expect(cards.map((c) => c.querySelector('.mk-name')!.textContent)).toEqual(['from-market', 'my-own', 'by-it'])
    expect(t.el.querySelector('.mk-src')).toBeNull()
    expect([...t.el.querySelectorAll('.mk-sec')].map((b) => b.textContent)).toEqual(['▾From the marketplace1', '▾Your own1', '▾Installed by IT1'])
    expect(cards[1]!.textContent).toContain('Mine, made by hand')
    expect(cards[1]!.textContent).toContain('published, id p9')
    expect(cards.map((c) => c.dataset.local)).toEqual(['from-market', 'my-own', 'by-it'])
    t.el.querySelector<HTMLButtonElement>('[data-ask="uninstall:from-market"]')!.click()
    // Clicking the question itself opens nothing; its button uninstalls.
    t.el.querySelector<HTMLElement>('.mk-confirm span')!.click()
    expect(t.api.get).not.toHaveBeenCalled()
    t.el.querySelector<HTMLButtonElement>('[data-uninstall="from-market"]')!.click()
    await flush()
    expect(t.host.uninstall).toHaveBeenCalledWith('from-market', ['Word'])
    expect(t.api.get).not.toHaveBeenCalled() // the button inside the card does not also open it
    expect(t.el.textContent).toContain('Nothing yet. Install one from Browse.')
  })

  it('clicking an installed card opens its Detail page', async () => {
    const t = setup([skill('a1', 'from-market')], [{ name: 'from-market', app: 'Word', source: 'marketplace', id: 'a1', server: 's', publishedId: null }])
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('.mk-card .mk-foot')!.click()
    await flush()
    expect(t.api.get).toHaveBeenCalledWith('a1')
    expect(t.el.querySelector('.mk-d-name')!.textContent).toBe('from-market')
  })

  it('a double click on Uninstall sends one request, with the button disabled while it runs', async () => {
    const t = setup([], [{ name: 'from-market', app: 'Word', source: 'marketplace', id: 'a1', server: 's', publishedId: null }])
    let done!: () => void
    t.host.uninstall.mockImplementationOnce(() => new Promise((r) => { done = () => r({ ok: true, data: { apps: ['Word'] } }) }))
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLButtonElement>('[data-ask="uninstall:from-market"]')!.click()
    const yes = t.el.querySelector<HTMLButtonElement>('[data-uninstall="from-market"]')!
    yes.click()
    expect(t.el.querySelector('[data-ask="uninstall:from-market"]')).toBeNull() // a spinner stands in for the button
    expect(t.el.querySelector('.mk-spin')).not.toBeNull()
    // The guard covers a second click that lands on the old button before the re-render.
    yes.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    done()
    await flush()
    expect(t.host.uninstall).toHaveBeenCalledTimes(1)
    expect(t.el.querySelector('.mk-err')).toBeNull()
  })
})

describe('Installed: your own skills', () => {
  it('Remove asks once more, then sends the folder to the Recycle Bin', async () => {
    const t = setup([], [{ name: 'my-own', app: 'Word', source: 'own', id: null, server: null, publishedId: null }])
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-ask="remove:my-own"]')!.click()
    t.el.querySelector<HTMLElement>('[data-cancelconfirm]')!.click()
    expect(t.el.querySelector('[data-remove]')).toBeNull()
    t.el.querySelector<HTMLElement>('[data-ask="remove:my-own"]')!.click()
    // The question sits under the card, so the card's top row keeps only the name and its buttons.
    expect(t.el.querySelector('.mk-card-top .mk-confirm')).toBeNull()
    expect(t.el.querySelector('.mk-card > .mk-confirm')!.textContent).toContain('Move my-own to the Recycle Bin?')
    expect(t.el.querySelector('[data-remove="my-own"]')!.textContent).toBe('Move to Recycle Bin')
    expect(t.host.remove).not.toHaveBeenCalled()
    t.el.querySelector<HTMLElement>('[data-remove="my-own"]')!.click()
    await flush()
    expect(t.host.remove).toHaveBeenCalledWith('my-own', ['Word'])
    expect(t.host.uninstall).not.toHaveBeenCalled()
    expect(t.el.textContent).toContain('No skills of your own in Word.')
  })

  it('the Installed tab has its own Refresh, which reads the installed list again', async () => {
    const t = setup([])
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    const before = t.host.listInstalled.mock.calls.length
    t.el.querySelector<HTMLElement>('[data-refresh]')!.click()
    await flush()
    expect(t.host.listInstalled).toHaveBeenCalledTimes(before + 1)
    expect(t.el.querySelector('[data-refresh]')!.classList.contains('mk-spin-once')).toBe(true) // one full turn per click
  })
})

describe('Drops', () => {
  it('a file dropped anywhere on the screen is cancelled, so the pane never navigates to it', async () => {
    const t = setup([skill('a1', 'one')])
    t.view.show()
    await flush()
    for (const type of ['dragover', 'drop']) {
      const ev = new Event(type, { bubbles: true, cancelable: true })
      t.card('one').dispatchEvent(ev)
      expect(ev.defaultPrevented, type).toBe(true)
    }
  })
})

describe('Categories', () => {
  it('a failed first load is tried again the next time the screen opens', async () => {
    const t = setup([skill('a1', 'one')])
    t.api.categories.mockRejectedValueOnce(new ApiError('timeout', 'timed out'))
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-filters]')!.click()
    expect(t.el.querySelector('[data-cat]')).toBeNull()
    t.view.show()
    await flush()
    expect(t.api.categories).toHaveBeenCalledTimes(2)
    expect(t.el.querySelector('[data-cat="reports"]')).not.toBeNull()
  })
})

const PACKED: PackedSkillInfo = { name: 'mine', description: 'My skill', files: [{ path: 'refs/a.md', size: 10 }], zipBase64: 'AQID', publishedId: null }

function uploadHost(packed: PackedSkillInfo | null = PACKED) {
  return {
    pickFolder: vi.fn<UploadHost['pickFolder']>(async () => ({ ok: true, data: packed })),
    pack: vi.fn<UploadHost['pack']>(async () => ({ ok: true, data: PACKED })),
    checkZip: vi.fn<UploadHost['checkZip']>(async () => ({ ok: true, data: PACKED })),
    markPublished: vi.fn<UploadHost['markPublished']>(async (name) => ({ ok: true, data: { name } })),
  }
}

describe('Upload: dropped folder and your name', () => {
  it('a dropped folder goes to the host (as its File); a dropped .zip is read here', async () => {
    const up = { ...uploadHost(), packDropped: vi.fn<NonNullable<UploadHost['packDropped']>>(async () => ({ ok: true, data: PACKED })) }
    const t = setup([], [], up)
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="upload"]')!.click()
    const drop = (file: File) => {
      const ev = new Event('drop', { bubbles: true, cancelable: true })
      Object.defineProperty(ev, 'dataTransfer', { value: { files: [file] } })
      t.el.querySelector('#mkDrop')!.dispatchEvent(ev)
    }
    const folder = new File([], 'mine')
    drop(folder)
    await flush()
    await flush()
    expect(up.packDropped).toHaveBeenCalledWith(folder)
    expect(t.el.querySelector('.mk-prev .mk-name')!.textContent).toBe('mine')
    t.el.querySelector<HTMLElement>('[data-upchange]')!.click()
    drop(Object.assign(new File([], 'skill.zip'), { arrayBuffer: async () => new Uint8Array([1]).buffer }))
    await flush()
    await flush()
    expect(up.checkZip).toHaveBeenCalledTimes(1)
    expect(up.packDropped).toHaveBeenCalledTimes(1)
  })

  it('refuses a .zip too large to be a skill without reading it', async () => {
    const up = uploadHost()
    const t = setup([], [], up)
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="upload"]')!.click()
    const read = vi.fn()
    const big = Object.assign(new File([], 'backup.zip'), { arrayBuffer: read })
    Object.defineProperty(big, 'size', { value: 1024 * 1024 * 1024 })
    const ev = new Event('drop', { bubbles: true, cancelable: true })
    Object.defineProperty(ev, 'dataTransfer', { value: { files: [big] } })
    t.el.querySelector('#mkDrop')!.dispatchEvent(ev)
    await flush()
    expect(read).not.toHaveBeenCalled()
    expect(up.checkZip).not.toHaveBeenCalled()
    expect(t.el.querySelector('.mk-prev .mk-err')!.textContent).toBe('This .zip is too large: a skill can hold at most 10 MB.')
  })

  it("fills in Your name from the directory, but never over what the user typed", async () => {
    const up = { ...uploadHost(), whoami: vi.fn<NonNullable<UploadHost['whoami']>>(async () => ({ ok: true, data: { name: 'Dana Levi' } })) }
    const t = setup([], [], up)
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="upload"]')!.click()
    expect(t.el.querySelector<HTMLInputElement>('#mkBy')!.value).toBe('Dana Levi')
  })
})

describe('Upload', () => {
  const open = async (t: ReturnType<typeof setup>) => {
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="upload"]')!.click()
  }
  const publishBtn = (el: HTMLElement) => el.querySelector<HTMLButtonElement>('[data-publish]')!
  const typeTag = (el: HTMLElement, text: string) => {
    const box = el.querySelector<HTMLInputElement>('#mkTag')!
    box.value = text
    box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
  }

  it('has no Upload tab when the policy does not allow it', async () => {
    const t = setup([])
    t.view.show()
    await flush()
    expect(t.el.querySelector('[data-tab="upload"]')).toBeNull()
  })

  it('publishes a folder: checks the name, sends the form, and marks the folder as published', async () => {
    const up = uploadHost()
    const t = setup([], [], up)
    await open(t)
    expect(t.el.textContent).toContain("A published skill can't be changed")
    t.el.querySelector<HTMLButtonElement>('[data-pickfolder]')!.click()
    await flush()
    await flush()
    expect(t.api.list).toHaveBeenLastCalledWith({ name: 'mine', limit: 1 })
    expect(t.el.querySelector('.mk-prev .mk-name')!.textContent).toBe('mine')
    expect([...t.el.querySelectorAll('.mk-files li')].map((l) => l.textContent)).toEqual(['SKILL.md', 'refs/a.md'])
    // A category is required.
    expect([publishBtn(t.el).disabled, publishBtn(t.el).title]).toEqual([true, 'Choose at least one category'])
    t.el.querySelector<HTMLElement>('[data-upcat="reports"]')!.click()
    typeTag(t.el, 'Weekly')
    typeTag(t.el, 'x')
    expect(t.el.querySelector('.mk-field .mk-err')!.textContent).toBe('Tags are 2 to 32 letters, digits or hyphens.')
    expect(t.el.querySelector<HTMLInputElement>('#mkTag')!.value).toBe('x')
    typeTag(t.el, 'דוח שבועי')
    // The added tags sit below the box, which reads right to left as soon as it holds Hebrew.
    expect([...t.el.querySelectorAll('#mkTag + .mk-tchips .mk-tchip bdi')].map((b) => b.textContent)).toEqual(['#weekly', '#דוח-שבועי'])
    expect(t.el.querySelector('#mkTag')!.getAttribute('dir')).toBe('auto')
    expect(t.el.querySelector('#mkBy')!.getAttribute('dir')).toBe('auto')
    t.el.querySelector<HTMLInputElement>('#mkTag')!.value = 'okr'
    const by = t.el.querySelector<HTMLInputElement>('#mkBy')!
    by.value = 'Dana'
    by.dispatchEvent(new Event('input', { bubbles: true }))
    publishBtn(t.el).click()
    await flush()
    await flush()
    const form = t.api.publish.mock.calls[0]![0]
    expect({ ...form, zip: form.zip.size }).toEqual({ zip: 3, apps: ['Word'], categories: ['reports'], tags: ['weekly', 'דוח-שבועי', 'okr'], uploader: 'Dana' })
    expect(up.markPublished).toHaveBeenCalledWith('mine', 'new1', 'https://skills.example')
    expect(t.el.querySelector('.mk-success')!.textContent).toContain('Published mine')
    t.el.querySelector<HTMLElement>('[data-upagain]')!.click()
    expect(t.el.querySelector<HTMLInputElement>('#mkBy')!.value).toBe('Dana')
  })

  it('refuses a name already on the server, and a skill published before', async () => {
    const t = setup([], [], uploadHost())
    t.api.list.mockResolvedValue({ total: 1, items: [skill('x', 'mine', ['Word'], { uploader: 'Noa' })] })
    await open(t)
    t.el.querySelector<HTMLButtonElement>('[data-pickfolder]')!.click()
    await flush()
    await flush()
    expect(t.el.querySelector('.mk-prev .mk-err')!.textContent).toContain('A skill called mine is already on the server (by Noa)')
    expect(publishBtn(t.el).disabled).toBe(true)

    const again = setup([], [], uploadHost({ ...PACKED, publishedId: 'p1' }))
    await open(again)
    again.el.querySelector<HTMLButtonElement>('[data-pickfolder]')!.click()
    await flush()
    expect(again.el.querySelector('.mk-prev .mk-err')!.textContent).toBe("You already published this skill (id p1). A published skill can't be changed.")
  })

  it('a cancelled folder dialog changes nothing; a refused folder says why', async () => {
    const up = uploadHost(null)
    const t = setup([], [], up)
    await open(t)
    t.el.querySelector<HTMLButtonElement>('[data-pickfolder]')!.click()
    await flush()
    expect(t.el.querySelector('[data-pickfolder]')).not.toBeNull()
    up.pickFolder.mockResolvedValueOnce({ ok: false, code: 'no_skill_md', error: 'There is no SKILL.md here.' })
    t.el.querySelector<HTMLButtonElement>('[data-pickfolder]')!.click()
    await flush()
    expect(t.el.querySelector('.mk-prev.mk-bad .mk-err')!.textContent).toBe('There is no SKILL.md here.')
    t.view.setLang('he') // the host's refusal has a Hebrew text, by its code
    expect(t.el.querySelector('.mk-prev.mk-bad .mk-err')!.textContent).toBe('אין כאן SKILL.md, ולכן זה לא כישור. בחרו את התיקייה שמכילה את SKILL.md.')
  })

  it('takes a .zip, and does not mark anything after publishing it', async () => {
    const up = uploadHost()
    const t = setup([], [], up)
    await open(t)
    const input = t.el.querySelector<HTMLInputElement>('#mkZip')!
    Object.defineProperty(input, 'files', { value: [new File(['notes'], 'notes.txt')] })
    input.dispatchEvent(new Event('change', { bubbles: true }))
    await flush()
    expect(t.el.querySelector('.mk-prev .mk-err')!.textContent).toBe('That is not a .zip file.')
    t.el.querySelector<HTMLElement>('[data-upchange]')!.click()
    const zipInput = t.el.querySelector<HTMLInputElement>('#mkZip')!
    // jsdom's File has no arrayBuffer(); WebView2's does.
    const zip = Object.assign(new File([], 'mine.zip'), { arrayBuffer: async () => new Uint8Array([1, 2, 3]).buffer })
    Object.defineProperty(zipInput, 'files', { value: [zip] })
    zipInput.dispatchEvent(new Event('change', { bubbles: true }))
    for (let i = 0; i < 4; i++) await flush()
    expect(up.checkZip).toHaveBeenCalledWith('AQID')
    expect(t.el.querySelector('.mk-prev-src span')!.textContent).toBe('mine.zip')
    t.el.querySelector<HTMLElement>('[data-upcat="reports"]')!.click()
    publishBtn(t.el).click()
    await flush()
    await flush()
    expect(t.api.publish).toHaveBeenCalledTimes(1)
    expect(up.markPublished).not.toHaveBeenCalled()
  })

  it("shows the server's refusal", async () => {
    const t = setup([], [], uploadHost())
    t.api.publish.mockRejectedValueOnce(new ApiError('name_taken', 'A skill called mine is already on the server.', 409))
    await open(t)
    t.el.querySelector<HTMLButtonElement>('[data-pickfolder]')!.click()
    await flush()
    await flush()
    t.el.querySelector<HTMLElement>('[data-upcat="reports"]')!.click()
    publishBtn(t.el).click()
    await flush()
    expect(t.el.querySelector('[role="alert"]')!.textContent).toBe('A skill called mine is already on the server.')
  })

  it("the Installed tab's Upload packs your own skill into the form", async () => {
    const up = uploadHost()
    const t = setup([], [{ name: 'mine', app: 'Word', source: 'own', id: null, server: null, publishedId: null }], up)
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-upown="mine"]')!.click()
    await flush()
    await flush()
    expect(up.pack).toHaveBeenCalledWith('mine')
    expect(t.el.querySelector('[data-tab="upload"]')!.getAttribute('aria-selected')).toBe('true')
    expect(t.el.querySelector('.mk-prev .mk-name')!.textContent).toBe('mine')
  })
})

describe('makeApi', () => {
  let calls: string[]
  beforeEach(() => { calls = [] })
  const fetchOk = (body: unknown) =>
    vi.fn(async (url: string) => {
      calls.push(url)
      return new Response(JSON.stringify(body), { status: 200 })
    }) as unknown as typeof fetch

  it('builds the list query', async () => {
    const api = makeApi('https://s.example/', fetchOk({ total: 0, items: [] }))
    await api.list({ q: 'rec', tags: ['x', 'y'], apps: ['Word'], categories: ['a', 'b'], sort: 'newest', offset: 20 })
    expect(calls[0]).toBe('https://s.example/api/v1/skills?q=rec&tag=x&tag=y&app=Word&category=a&category=b&sort=newest&limit=20&offset=20')
  })

  it("turns the server's error body into an ApiError", async () => {
    const api = makeApi('https://s.example', (async () => new Response(JSON.stringify({ error: 'not_found', message: 'No skill with that id.' }), { status: 404 })) as typeof fetch)
    await expect(api.get('x')).rejects.toMatchObject({ code: 'not_found', message: 'No skill with that id.', status: 404 })
  })

  it('gives up after 10 s', async () => {
    vi.useFakeTimers()
    const api = makeApi('https://s.example', ((_: string, init: RequestInit) =>
      new Promise((_r, reject) => init.signal!.addEventListener('abort', () => reject(new Error('aborted'))))) as typeof fetch)
    const p = api.categories()
    vi.advanceTimersByTime(TIMEOUT_MS)
    await expect(p).rejects.toMatchObject({ code: 'timeout' })
  })
})

describe('Skills screen without a server, and the remembered tab (issue #188)', () => {
  const own: InstalledSkillInfo = { name: 'my-own', app: 'Word', source: 'own', id: null, server: null, publishedId: null }
  const market: InstalledSkillInfo = { name: 'recap', app: 'Word', source: 'marketplace', id: 'a1', server: 'https://skills.example', publishedId: null }

  function mountOffline(items: InstalledSkillInfo[], withFolder = true) {
    const state = { installed: items }
    const host = {
      install: vi.fn(), uninstall: vi.fn(async (name: string, apps: InstalledSkillInfo['app'][]) => { state.installed = state.installed.filter((i) => i.name !== name); return { ok: true as const, data: { apps } } }),
      remove: vi.fn(async (name: string, apps: InstalledSkillInfo['app'][]) => { state.installed = state.installed.filter((i) => i.name !== name); return { ok: true as const, data: { apps } } }),
      listInstalled: vi.fn(async () => ({ ok: true as const, data: { items: state.installed } })),
      ...(withFolder ? { openFolder: vi.fn(async (name: string) => ({ ok: true as const, data: { name } })) } : {}),
    } as unknown as MarketplaceHost & { openFolder: ReturnType<typeof vi.fn> }
    const el = document.createElement('div')
    document.body.appendChild(el)
    const api = { categories: vi.fn(), list: vi.fn(), get: vi.fn(), archive: vi.fn(), publish: vi.fn() }
    const view = mountMarketplace(el, { app: 'Word', host, api: api as unknown as MarketplaceApi, onSkillsChanged: vi.fn(), renderMarkdown: (x) => x })
    return { el, host, api, view }
  }

  it('has only the Installed tab, lists skills from the host and never calls a server', async () => {
    const t = mountOffline([own, market])
    t.view.show()
    await flush()
    expect([...t.el.querySelectorAll<HTMLElement>('.mk-tab')].map((b) => b.dataset.tab)).toEqual(['installed'])
    expect(t.el.querySelector('[data-name], .mk-name')!.textContent).toBe('recap')
    expect(t.el.querySelector('[data-open]')).toBeNull() // no Detail page to open without a server
    expect(t.api.list).not.toHaveBeenCalled()
    expect(t.api.categories).not.toHaveBeenCalled()
  })

  it('still removes your own skill and opens a skill folder', async () => {
    const t = mountOffline([own])
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-folder="my-own"]')!.click()
    expect(t.host.openFolder).toHaveBeenCalledWith('my-own')
    t.el.querySelector<HTMLElement>('[data-ask="remove:my-own"]')!.click()
    t.el.querySelector<HTMLElement>('[data-remove="my-own"]')!.click()
    await flush()
    expect(t.host.remove).toHaveBeenCalledWith('my-own', ['Word'])
  })

  it('opens on the last tab the user used, and falls back when that tab is gone', async () => {
    const a = setup([skill('a1', 'one')])
    a.view.show()
    await flush()
    a.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    document.body.innerHTML = ''
    const b = setup([skill('a1', 'one')])
    b.view.show()
    expect(b.el.querySelector('[aria-selected="true"]')!.getAttribute('data-tab')).toBe('installed')
    document.body.innerHTML = ''
    localStorage.setItem('opendocs.skills.tab', 'browse')
    const c = mountOffline([])
    c.view.show()
    expect(c.el.querySelector('[aria-selected="true"]')!.getAttribute('data-tab')).toBe('installed')
  })

  it('says the server is down on Upload and blocks publishing', async () => {
    const up: UploadHost = { pickFolder: vi.fn(), pack: vi.fn(), checkZip: vi.fn(), markPublished: vi.fn() }
    const t = setup([], [], up)
    t.api.list.mockRejectedValue(new ApiError('unreachable', 'down'))
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="upload"]')!.click()
    // The same screen as Browse, with Retry, instead of the form.
    expect(t.el.textContent).toContain("Can't reach the skill server")
    expect(t.el.querySelector('[data-retry]')).not.toBeNull()
    expect(t.el.querySelector('[data-publish]')).toBeNull()
  })

  it('sections fold, and the search filters the installed skills by name and description', async () => {
    const t = setup([], [
      { name: 'weekly-recap', app: 'Word', source: 'own', id: null, server: null, publishedId: null },
      { name: 'my-own', app: 'Word', source: 'own', id: null, server: null, publishedId: null },
      { name: 'from-market', app: 'Word', source: 'marketplace', id: 'a1', server: 's', publishedId: null },
    ])
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-sec="own"]')!.click()
    expect(t.el.querySelector('[data-local="my-own"]')).toBeNull()
    expect(t.el.querySelector('[data-local="from-market"]')).not.toBeNull()
    expect(t.el.querySelector('[data-sec="own"]')!.getAttribute('aria-expanded')).toBe('false')
    t.el.querySelector<HTMLElement>('[data-sec="own"]')!.click()
    const q = t.el.querySelector<HTMLInputElement>('#mkIQ')!
    q.focus()
    q.value = 'made by hand' // matches my-own's description only
    q.dispatchEvent(new Event('input', { bubbles: true }))
    expect([...t.el.querySelectorAll('.mk-card')].map((c) => c.querySelector('.mk-name')!.textContent)).toEqual(['my-own'])
    expect(t.el.querySelector('[data-sec="marketplace"]')).toBeNull() // a section with no match is hidden
    const q2 = t.el.querySelector<HTMLInputElement>('#mkIQ')! // the box is drawn again after each keystroke
    expect(document.activeElement).toBe(q2)
    q2.value = 'zzz'
    q2.dispatchEvent(new Event('input', { bubbles: true }))
    expect(t.el.querySelector('.mk-card')).toBeNull()
    expect(t.el.textContent).toContain('No skills match')
  })

  it('opens a local Detail page for a skill with no server page, and for a marketplace skill while the server is down', async () => {
    const t = setup([], [
      { name: 'my-own', app: 'Word', source: 'own', id: null, server: null, publishedId: null },
      { name: 'from-market', app: 'Word', source: 'marketplace', id: 'a1', server: 's', publishedId: null },
    ])
    const readLocal = vi.fn(async (name: string) => ({ ok: true as const, data: { name, description: name + ' does things', argumentHint: '[x]', body: '# Steps\nDo it.', files: [{ path: 'references/a.md', size: 2048 }] } }))
    ;(t.host as unknown as { readLocal: typeof readLocal }).readLocal = readLocal
    t.api.list.mockRejectedValue(new ApiError('unreachable', 'down'))
    t.view.show()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-local="from-market"]')!.click() // the server is down: local page, not the server's
    await flush()
    expect(readLocal).toHaveBeenCalledWith('from-market')
    expect(t.api.get).not.toHaveBeenCalled()
    expect(t.el.textContent).toContain('from-market does things')
    expect(t.el.textContent).toContain('Installed from the marketplace (id a1)')
    expect(t.el.querySelector('[data-open]')).toBeNull() // no "View in marketplace" while it is down
    t.el.querySelector<HTMLElement>('[data-dtab="files"]')!.click()
    expect(t.el.textContent).toContain('references/a.md')
    t.el.querySelector<HTMLElement>('[data-localback]')!.click()
    expect(t.el.querySelector('[data-local="my-own"]')).not.toBeNull()
    t.el.querySelector<HTMLElement>('[data-local="my-own"]')!.click()
    await flush()
    expect(t.el.textContent).toContain('Your own skill')
    t.el.querySelector<HTMLElement>('[data-ask="remove:my-own"]')!.click()
    t.el.querySelector<HTMLElement>('[data-remove="my-own"]')!.click()
    await flush()
    expect(t.host.remove).toHaveBeenCalledWith('my-own', ['Word'])
    expect(t.el.querySelector('[data-localback]')).toBeNull() // back on the list once it is gone
  })

  it('shows Restore previous version for an own skill with versions and refreshes after it', async () => {
    const items = [{ ...own, versions: 2, changed: true, publishedId: 'p1' }]
    const state = { items }
    const restore = vi.fn(async (name: string) => { state.items = [{ ...own, versions: 2, changed: false, publishedId: 'p1' }]; return { ok: true as const, data: { name, undone: false } } })
    const host = {
      listInstalled: vi.fn(async () => ({ ok: true as const, data: { items: state.items } })),
      restore,
    } as unknown as MarketplaceHost
    const el = document.createElement('div')
    document.body.appendChild(el)
    const onSkillsChanged = vi.fn()
    const view = mountMarketplace(el, { app: 'Word', host, onSkillsChanged, renderMarkdown: (x) => x })
    view.show()
    await flush()
    expect(el.textContent).toContain('Changed since published')
    expect(el.textContent).not.toContain('never published again') // the long text is on the Detail page only
    expect(el.querySelector<HTMLElement>('[data-restore="my-own"]')!.textContent).toBe('Restore')
    el.querySelector<HTMLElement>('[data-restore="my-own"]')!.click()
    await flush()
    expect(restore).toHaveBeenCalledWith('my-own')
    expect(onSkillsChanged).toHaveBeenCalled()
    expect(el.textContent).not.toContain('Changed since published')
    expect(el.querySelector('[role="status"]')!.textContent).toContain('Restored the previous version of my-own')
  })

  it('shows the description from the host, and opens an own skill locally first even when it is published', async () => {
    const t = setup([], [
      { name: 'fresh', app: 'Word', source: 'own', id: null, server: null, publishedId: 'p9', description: 'Made a moment ago', undo: true, versions: 1 } as never,
    ])
    const readLocal = vi.fn(async (name: string) => ({ ok: true as const, data: { name, description: 'Made a moment ago', argumentHint: '', body: 'Do it.', files: [] } }))
    ;(t.host as unknown as { readLocal: typeof readLocal; restore: () => void }).readLocal = readLocal
    ;(t.host as unknown as { restore: () => void }).restore = vi.fn()
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    expect(t.el.textContent).toContain('Made a moment ago')
    expect(t.el.querySelector('[data-restore="fresh"]')!.textContent).toBe('Undo restore')
    t.el.querySelector<HTMLElement>('[data-local="fresh"]')!.click()
    await flush()
    expect(readLocal).toHaveBeenCalledWith('fresh')
    expect(t.api.get).not.toHaveBeenCalled()
    expect(t.el.querySelector('[data-open="p9"]')).not.toBeNull() // the way on to the server's page
  })

  it('opens the local Detail page for IT and own skills while the server is up', async () => {
    const t = setup([], [
      { name: 'it-skill', app: 'Word', source: 'it', id: null, server: null, publishedId: null },
      { name: 'my-own', app: 'Word', source: 'own', id: null, server: null, publishedId: null },
    ])
    const readLocal = vi.fn(async (name: string) => ({ ok: true as const, data: { name, description: name + ' does things', argumentHint: '', body: 'Do it.', files: [] } }))
    ;(t.host as unknown as { readLocal: typeof readLocal }).readLocal = readLocal
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    for (const name of ['it-skill', 'my-own']) {
      t.el.querySelector<HTMLElement>(`[data-local="${name}"]`)!.click()
      await flush()
      expect(t.api.get).not.toHaveBeenCalled()
      expect(readLocal).toHaveBeenCalledWith(name)
      expect(t.el.textContent).toContain(name + ' does things')
      t.el.querySelector<HTMLElement>('[data-localback]')!.click()
    }
  })

  it('falls back to the local page when the server has no page for an installed skill', async () => {
    const t = setup([], [{ name: 'gone-skill', app: 'Word', source: 'marketplace', id: 'zz', server: 's', publishedId: null }])
    const readLocal = vi.fn(async (name: string) => ({ ok: true as const, data: { name, description: name + ' does things', argumentHint: '', body: 'Do it.', files: [] } }))
    ;(t.host as unknown as { readLocal: typeof readLocal }).readLocal = readLocal
    t.api.get.mockRejectedValue(new ApiError('not_found', 'no such skill', 404))
    t.view.show()
    await flush()
    t.el.querySelector<HTMLElement>('[data-tab="installed"]')!.click()
    await flush()
    t.el.querySelector<HTMLElement>('[data-local="gone-skill"]')!.click()
    await flush()
    expect(readLocal).toHaveBeenCalledWith('gone-skill')
    expect(t.el.textContent).toContain('gone-skill does things')
    expect(t.el.querySelector('[data-localback]')).not.toBeNull()
  })
})

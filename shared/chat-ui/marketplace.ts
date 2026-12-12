// The Marketplace screen: Browse (search, filters, cards), a skill's Detail page, and Installed. It talks to the skill
// server through marketplace-api.ts and to the add-in host (installs, uninstalls, the installed list) through `host`,
// so it knows nothing about WebView2. See marketplace.ts.md.
import { ApiError, makeApi, OFFICE_APPS, toBase64, type Category, type MarketplaceApi, type OfficeApp, type SkillDetail, type SkillSummary, type Sort } from './marketplace-api'
import { mt, type MarketLang } from './marketplace-strings'

export type { OfficeApp } from './marketplace-api'

export type HostReply<T> = { ok: true; data: T } | { ok: false; code: string; error: string }

export interface InstalledSkillInfo {
  name: string
  app: OfficeApp
  source: 'marketplace' | 'own' | 'it'
  id: string | null
  server: string | null
  publishedId: string | null
}

export interface MarketplaceHost {
  install(skill: { id: string; name: string; server: string; sha256: string; zipBase64: string; apps: OfficeApp[]; replace?: boolean }): Promise<HostReply<{ apps: OfficeApp[] }>>
  uninstall(name: string, apps: OfficeApp[]): Promise<HostReply<{ apps: OfficeApp[] }>>
  /** One of the user's own skill folders, to the Recycle Bin. */
  remove(name: string, apps: OfficeApp[]): Promise<HostReply<{ apps: OfficeApp[] }>>
  listInstalled(): Promise<HostReply<{ items: InstalledSkillInfo[] }>>
}

export interface MarketplaceOptions {
  serverUrl: string
  /** The app this pane runs in: the app filter starts on it, and a card's button speaks for it. */
  app: OfficeApp
  host: MarketplaceHost
  renderMarkdown(src: string): string
  /** This app's own skills' descriptions, for the Installed tab. */
  describe?: (name: string) => string | undefined
  /** A skill was installed or removed (the chat shows its "start a new chat" banner). */
  onSkillsChanged(): void
  /** Tests pass a fake; the default calls the server with fetch. */
  api?: MarketplaceApi
}

export interface MarketplaceView {
  /** The screen came on: the first time loads everything, later times refresh the installed list. */
  show(): void
  setLang(lang: MarketLang): void
}

type Status = 'it' | 'na' | 'install' | 'installed' | 'yours' | 'replace'

const LETTER: Record<OfficeApp, string> = { Word: 'W', Excel: 'X', PowerPoint: 'P', Outlook: 'O' }
const SEARCH_DEBOUNCE_MS = 250

function esc(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!)
}

const compact = (n: number) => (n >= 1000 ? (n / 1000).toFixed(1).replace(/\.0$/, '') + 'k' : String(n))

export function mountMarketplace(el: HTMLElement, opts: MarketplaceOptions): MarketplaceView {
  const api = opts.api ?? makeApi(opts.serverUrl)
  const app = opts.app
  const st = {
    lang: 'en' as MarketLang,
    tab: 'browse' as 'browse' | 'installed',
    q: '',
    appF: app as OfficeApp | 'all',
    cats: new Set<string>(),
    sort: 'downloads' as Sort,
    items: [] as SkillSummary[],
    total: 0,
    loading: false,
    error: null as ApiError | null,
    categories: [] as Category[],
    installed: [] as InstalledSkillInfo[],
    installedError: '',
    installedLoading: false,
    filtersOpen: false,
    /** When ↻ was last clicked: it turns once from then, across re-renders. */
    spunAt: 0,
    /** The own skill whose Remove was clicked once: its button now asks to confirm. */
    confirmRemove: null as string | null,
    detailId: null as string | null,
    detail: null as SkillDetail | null,
    /** Why the Detail page could not load: the server is unreachable (shows Retry), the skill is gone, or a message. */
    detailError: null as { kind: 'offline' | 'gone' | 'other'; text: string } | null,
    dApps: new Set<OfficeApp>(),
    dtab: 'instructions' as 'instructions' | 'files',
    busy: new Set<string>(),
    /** per skill id: the line under its install button after the last install/uninstall. A string key with its apps,
     * translated when drawn (so a language change updates it), or the host's own error text. */
    note: new Map<string, { ok: true; key: string; apps: OfficeApp[] } | { ok: false; text: string }>(),
  }
  let started = false
  let listSeq = 0
  let detailSeq = 0
  let searchTimer: ReturnType<typeof setTimeout> | undefined

  const t = (key: string, ...args: Array<string | number>) => mt(key, st.lang, ...args)

  // ---- data ----

  async function loadList(more = false): Promise<void> {
    const seq = ++listSeq
    st.loading = true
    if (!more) st.error = null
    render()
    // Commas separate alternatives ("pivot, #weekly"): words go to the server's search, #tags to its tag filter.
    const parts = st.q.split(',').map((p) => p.trim()).filter(Boolean)
    const words = parts.filter((p) => !p.startsWith('#'))
    const tags = parts.filter((p) => p.startsWith('#')).map((p) => p.slice(1).trim().toLowerCase()).filter(Boolean)
    try {
      const page = await api.list({
        q: words.length ? words.join(', ') : undefined,
        tags,
        apps: st.appF === 'all' ? [] : [st.appF],
        categories: [...st.cats],
        sort: st.sort,
        offset: more ? st.items.length : 0,
      })
      if (seq !== listSeq) return // a newer search replaced this one
      st.items = more ? [...st.items, ...page.items] : page.items
      st.total = page.total
      st.error = null
    } catch (e) {
      if (seq !== listSeq) return
      st.error = e instanceof ApiError ? e : new ApiError('unreachable', String(e))
    }
    st.loading = false
    render()
  }

  async function loadCategories(): Promise<void> {
    try {
      st.categories = await api.categories()
      render()
    } catch {
      // The list's own call shows the server as unreachable; Retry loads these again.
    }
  }

  async function refreshInstalled(): Promise<void> {
    st.installedLoading = true
    const reply = await opts.host.listInstalled().finally(() => (st.installedLoading = false))
    if (reply.ok) {
      st.installed = reply.data.items
      st.installedError = ''
    } else {
      st.installedError = reply.error
    }
    render()
  }

  async function openDetail(id: string): Promise<void> {
    const seq = ++detailSeq
    st.tab = 'browse'
    st.detailId = id
    st.detail = null
    st.detailError = null
    st.dtab = 'instructions'
    render()
    el.scrollTop = 0
    try {
      const d = await api.get(id)
      if (seq !== detailSeq) return
      st.detail = d
      const first = d.apps.includes(app) ? app : d.apps[0]
      st.dApps = new Set(first && status(d, first) !== 'it' ? [first] : [])
    } catch (e) {
      if (seq !== detailSeq) return
      const err = e instanceof ApiError ? e : new ApiError('unreachable', String(e))
      st.detailError = {
        kind: err.status === 404 ? 'gone' : err.code === 'timeout' || err.code === 'unreachable' ? 'offline' : 'other',
        text: err.message,
      }
    }
    render()
  }

  // Everything from the server again: the list (kept on screen until the answer), the categories, the installed list.
  function refreshAll(): void {
    void loadList()
    if (st.categories.length === 0) void loadCategories()
    void refreshInstalled()
  }

  // ---- what a skill's button says in one app ----

  function status(s: { id: string; name: string; apps: OfficeApp[] }, a: OfficeApp): Status {
    if (st.installed.some((i) => i.source === 'it' && i.app === a && i.name === s.name)) return 'it'
    if (!s.apps.includes(a)) return 'na'
    const cur = st.installed.find((i) => i.source !== 'it' && i.app === a && i.name === s.name)
    if (!cur) return 'install'
    if (cur.source === 'marketplace' && cur.id === s.id) return 'installed'
    if (cur.source === 'own' && cur.publishedId === s.id) return 'yours'
    return 'replace'
  }

  const appList = (apps: OfficeApp[]) => apps.join(t('and'))

  async function install(s: { id: string; name: string }, apps: OfficeApp[], replace: boolean): Promise<void> {
    st.busy.add(s.id)
    st.note.delete(s.id)
    render()
    try {
      const { zip, sha256 } = await api.archive(s.id)
      const reply = await opts.host.install({ id: s.id, name: s.name, server: opts.serverUrl, sha256, zipBase64: toBase64(zip), apps, replace })
      if (reply.ok) {
        st.note.set(s.id, { ok: true, key: 'installedDone', apps: reply.data.apps })
        opts.onSkillsChanged()
        await refreshInstalled()
      } else {
        st.note.set(s.id, { ok: false, text: reply.error })
      }
    } catch (e) {
      st.note.set(s.id, { ok: false, text: e instanceof Error ? e.message : String(e) })
    }
    st.busy.delete(s.id)
    render()
  }

  // One at a time per skill: a double click must not send a second uninstall that then fails with "not installed".
  // `own`: the user's own folder, which the host sends to the Recycle Bin instead.
  async function uninstall(name: string, apps: OfficeApp[], noteId: string | null, own = false): Promise<void> {
    const key = 'uninstall:' + name
    if (st.busy.has(key)) return
    st.busy.add(key)
    st.confirmRemove = null
    render()
    try {
      const reply = await (own ? opts.host.remove(name, apps) : opts.host.uninstall(name, apps))
      if (reply.ok) {
        if (noteId) st.note.set(noteId, { ok: true, key: 'uninstalledDone', apps: reply.data.apps })
        opts.onSkillsChanged()
        await refreshInstalled()
      } else {
        if (noteId) st.note.set(noteId, { ok: false, text: reply.error })
        else st.installedError = reply.error
      }
    } finally {
      st.busy.delete(key)
      render()
    }
  }

  // ---- rendering ----

  const badges = (apps: OfficeApp[]) =>
    `<span class="mk-badges">${apps.map((a) => `<span class="mk-ab mk-ab-${a}" title="${a}">${LETTER[a]}</span>`).join('')}</span>`
  const catLabel = (id: string) => {
    const c = st.categories.find((k) => k.id === id)
    return c ? c[st.lang] : id
  }
  function ago(iso: string): string {
    const days = Math.max(0, Math.floor((Date.now() - Date.parse(iso)) / 86_400_000))
    if (!Number.isFinite(days)) return ''
    if (days === 0) return t('today')
    if (days === 1) return t('yesterday')
    if (days < 30) return t('daysAgo', days)
    if (days < 365) return t('monthsAgo', Math.max(1, Math.round(days / 30)))
    return t('yearsAgo', Math.floor(days / 365))
  }
  const SPIN_MS = 600
  // Loading spins until the answer; otherwise a click turns it once. The negative delay keeps that turn going smoothly
  // when a re-render replaces the button halfway through.
  const refreshBtn = (spinning: boolean) => {
    const since = Date.now() - st.spunAt
    const once = !spinning && since < SPIN_MS
    return `<button type="button" class="mk-refresh${spinning ? ' mk-spinning' : once ? ' mk-spin-once' : ''}"${once ? ` style="animation-delay:-${since}ms"` : ''} data-refresh title="${esc(t('refresh'))}" aria-label="${esc(t('refresh'))}">&#8635;</button>`
  }
  const spinner = (label: string) => `<button class="mk-act" disabled><span class="mk-spin"></span>${esc(label)}</button>`

  function cardButton(s: SkillSummary): string {
    if (st.busy.has(s.id)) return spinner(t('installing'))
    switch (status(s, app)) {
      case 'it': return `<button class="mk-act mk-off" disabled title="${esc(t('installedByItTitle'))}">${esc(t('installedByIt'))}</button>`
      case 'na': return `<button class="mk-act mk-off" disabled>${esc(t('notFor', app))}</button>`
      case 'installed': return `<button class="mk-act mk-done" disabled>&#10003; ${esc(t('installed'))}</button>`
      case 'yours': return `<button class="mk-act mk-done" disabled title="${esc(t('yoursTitle'))}">&#10003; ${esc(t('yours'))}</button>`
      case 'replace': return `<button class="mk-act mk-warn" data-open="${esc(s.id)}">${esc(t('replaceDots'))}</button>`
      default: return `<button class="mk-act" data-install="${esc(s.id)}">${esc(t('install'))}</button>`
    }
  }

  const tagsHtml = (tags: string[]) => tags.map((tg) => `<button type="button" class="mk-tag" data-tag="${esc(tg)}">#${esc(tg)}</button>`).join('')
  const noteHtml = (id: string) => {
    const n = st.note.get(id)
    if (!n) return ''
    return `<div class="mk-note${n.ok ? ' mk-ok' : ' mk-err'}" role="status">${esc(n.ok ? t(n.key, appList(n.apps)) : n.text)}</div>`
  }
  // "Back" points the way the page reads: left in English, right in Hebrew.
  const backArrow = () => (st.lang === 'he' ? '&rarr;' : '&larr;')

  function offlineHtml(retryAttr = 'data-retry'): string {
    return `<div class="mk-empty"><b>${esc(t('offlineTitle'))}</b>${esc(t('offlineBody', opts.serverUrl.replace(/^https?:\/\//, '')))}` +
      `<br><br><button class="mk-act mk-ghost" ${retryAttr}>${esc(t('retry'))}</button></div>`
  }

  function browseHtml(): string {
    const appChips = (['all', ...OFFICE_APPS] as const)
      .map((a) => `<button type="button" class="mk-chip" data-appf="${a}" aria-pressed="${st.appF === a}">${a === 'all' ? esc(t('allApps')) : badges([a]) + a}</button>`)
      .join('')
    const catChips = st.categories
      .map((c) => `<button type="button" class="mk-chip" data-cat="${esc(c.id)}" aria-pressed="${st.cats.has(c.id)}">${esc(c[st.lang])}</button>`)
      .join('')
    // The screen starts on this app; "Clear filters" goes back there, so only a change from that counts as filtered.
    const filtered = st.q.trim() !== '' || st.cats.size > 0 || st.appF !== app
    const sortPills = (['downloads', 'newest', 'name'] as const)
      .map((s) => `<button type="button" class="mk-seg" data-sort="${s}" aria-pressed="${st.sort === s}">${esc(t('sort' + s[0]!.toUpperCase() + s.slice(1)))}</button>`)
      .join('')
    // How many filters differ from how the screen opens, shown on the "More filters" button while they are hidden.
    const changed = (st.appF !== app ? 1 : 0) + st.cats.size
    const head =
      `<div class="mk-search"><input id="mkQ" type="search" autocomplete="off" placeholder="${esc(t('searchPlaceholder'))}" aria-label="${esc(t('searchPlaceholder'))}" value="${esc(st.q)}">${refreshBtn(st.loading)}</div>` +
      `<div class="mk-chips"><button type="button" class="mk-chip" data-filters aria-expanded="${st.filtersOpen}">${esc(t('moreFilters'))}` +
      `${changed ? ` <span class="mk-count">${changed}</span>` : ''} <span class="mk-caret" aria-hidden="true">${st.filtersOpen ? '&#9652;' : '&#9662;'}</span></button>` +
      (filtered ? `<button type="button" class="mk-chip mk-clear" data-clear>&#10005; ${esc(t('clearFilters'))}</button>` : '') + `</div>` +
      (st.filtersOpen ? `<div class="mk-filters"><div class="mk-chips">${appChips}</div>${catChips ? `<div class="mk-chips">${catChips}</div>` : ''}</div>` : '')
    if (st.error) return head + offlineHtml()
    const countText = st.loading && st.items.length === 0 ? t('loading') : st.total === 1 ? t('count1') : t('countN', st.total)
    const row =
      `<div class="mk-row"><span>${esc(countText)}</span>` +
      `<span class="mk-segs" role="group" aria-label="${esc(t('sortLabel'))}">${sortPills}</span></div>`
    const cards = st.items
      .map(
        (s) =>
          `<div class="mk-card" tabindex="0" data-open="${esc(s.id)}">` +
          `<div class="mk-card-top"><div class="mk-name" dir="ltr">${esc(s.name)}</div>${cardButton(s)}</div>` +
          `<div class="mk-desc" dir="auto">${esc(s.description)}</div>` +
          `<div class="mk-meta">${badges(s.apps)}<span class="mk-cat">${esc(s.categories.map(catLabel).join(', '))}</span>${tagsHtml(s.tags.slice(0, 3))}</div>` +
          `<div class="mk-foot">${esc(t('by', s.uploader ?? t('anonymous')))} · ${esc(t('downloads', compact(s.downloads)))} · ${esc(ago(s.createdAt))}</div>` +
          noteHtml(s.id) +
          `</div>`,
      )
      .join('')
    const empty = !st.loading && st.items.length === 0
      ? `<div class="mk-empty"><b>${esc(t('noResultsTitle'))}</b>${esc(t('noResultsBody'))}${filtered ? `<br><br><button class="mk-act mk-ghost" data-clear>${esc(t('clearFilters'))}</button>` : ''}</div>`
      : ''
    const more = st.items.length < st.total
      ? st.loading ? `<div class="mk-more-wrap">${spinner(t('loading'))}</div>` : `<button type="button" class="mk-act mk-ghost mk-more" data-more>${esc(t('showMore', st.total - st.items.length))}</button>`
      : ''
    return head + row + cards + empty + more
  }

  function detailHtml(): string {
    const back = `<button type="button" class="mk-link mk-back" data-back>${backArrow()} ${esc(t('back'))}</button>`
    if (st.detailError) {
      const e = st.detailError
      if (e.kind === 'offline') return back + offlineHtml('data-retrydetail')
      return back + `<div class="mk-empty">${esc(e.kind === 'gone' ? t('notFound') : e.text)}</div>`
    }
    const s = st.detail
    if (!s) return back + `<div class="mk-empty">${esc(t('loading'))}</div>`
    const rows = s.apps
      .map((a) => {
        const stt = status(s, a)
        const note = { it: 'noteIt', installed: 'noteInstalled', yours: 'noteYours', replace: 'noteReplace' }[stt as string]
        return `<label><input type="checkbox" data-dapp="${a}"${st.dApps.has(a) ? ' checked' : ''}${stt === 'it' ? ' disabled' : ''}>${badges([a])} ${a}` +
          (note ? ` <span class="mk-hint">${esc(t(note))}</span>` : '') + `</label>`
      })
      .join('')
    const todo = [...st.dApps].filter((a) => ['install', 'replace'].includes(status(s, a)))
    const repl = todo.filter((a) => status(s, a) === 'replace')
    const label = repl.length
      ? todo.length === 1 ? t('replaceInOne', todo[0]!) : t('replaceInN', todo.length)
      : todo.length === 1 ? t('installInOne', todo[0]!) : t('installInN', todo.length)
    const installBtn = st.busy.has(s.id)
      ? spinner(t('installing'))
      : todo.length
        ? `<button class="mk-act${repl.length ? ' mk-warn' : ''}" data-dinstall>${esc(label)}</button>`
        : [...st.dApps].some((a) => ['installed', 'yours'].includes(status(s, a)))
          ? `<button class="mk-act mk-done" disabled>&#10003; ${esc(t('installed'))}</button>`
          : `<button class="mk-act mk-off" disabled>${esc(t('tickAnApp'))}</button>`
    // Uninstall follows the ticks, like Install: only the ticked apps that have this skill from the marketplace.
    const removable = [...st.dApps].filter((a) => status(s, a) === 'installed')
    const uninstallLabel = removable.length === 1 ? t('uninstallFromOne', removable[0]!) : t('uninstallFromN', removable.length)
    const clash = repl
      .map((a) => {
        const cur = st.installed.find((i) => i.source !== 'it' && i.app === a && i.name === s.name)
        return `<div class="mk-clash">${esc(t(cur?.source === 'own' ? 'clashOwn' : 'clashOther', a, s.name))}</div>`
      })
      .join('')
    const fm = `---\nname: ${s.name}\ndescription: ${s.description}${s.argumentHint ? '\nargument-hint: ' + s.argumentHint : ''}\n---`
    const files =
      `<div class="mk-list"><div class="mk-li"><span class="mk-mono">SKILL.md</span></div>` +
      s.files.map((f) => `<div class="mk-li"><span class="mk-mono">${esc(f.path)}</span><span class="mk-sub">${esc(t('kb', (f.size / 1024).toFixed(1)))}</span></div>`).join('') +
      `</div>`
    return (
      back +
      `<div class="mk-d-name" dir="ltr">${esc(s.name)}</div><div class="mk-d-id">${esc(t('idLabel', s.id))}</div>` +
      `<p class="mk-d-desc" dir="auto">${esc(s.description)}</p>` +
      `<div class="mk-works"><span>${esc(t('worksIn'))}</span>${s.apps.map((a) => `<span class="mk-pill">${badges([a])}${a}</span>`).join('')}</div>` +
      `<div class="mk-stats"><span>${esc(t('by', s.uploader ?? t('anonymous')))}</span><span>${esc(t('downloads', compact(s.downloads)))}</span><span>${esc(t('uploaded', ago(s.createdAt)))}</span></div>` +
      `<div class="mk-meta mk-d-meta"><span class="mk-cat">${esc(s.categories.map(catLabel).join(', '))}</span>${tagsHtml(s.tags)}</div>` +
      `<div class="mk-box"><div class="mk-box-label">${esc(t('installIn'))}</div><div class="mk-checks">${rows}</div>${clash}` +
      `<div class="mk-box-actions">${installBtn}${removable.length && !st.busy.has(s.id) ? `<button class="mk-act mk-danger" data-duninstall>${esc(uninstallLabel)}</button>` : ''}</div>` +
      `<div class="mk-hint mk-start">${esc(t('startWith'))} <code dir="ltr">/${esc(s.name)}${s.argumentHint ? ' ' + esc(s.argumentHint) : ''}</code></div>` +
      noteHtml(s.id) +
      `</div>` +
      `<div class="mk-subtabs" role="tablist">` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="instructions" aria-selected="${st.dtab === 'instructions'}">${esc(t('tabInstructions'))}</button>` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="files" aria-selected="${st.dtab === 'files'}">${esc(t('tabFiles', s.files.length + 1))}</button></div>` +
      (st.dtab === 'instructions' ? `<pre class="mk-fm" dir="ltr">${esc(fm)}</pre><div class="mk-md" dir="auto">${opts.renderMarkdown(s.body)}</div>` : files)
    )
  }

  // The Installed tab: one card per skill in this app, like Browse. A card with a server id (from the marketplace, or
  // one of yours you published) opens its Detail page anywhere you click; the others have nothing to open.
  function installedHtml(): string {
    const mine = st.installed.filter((i) => i.app === app)
    const card = (i: InstalledSkillInfo, openId: string | null, foot: string, button: string) => {
      const desc = opts.describe?.(i.name) ?? ''
      const src = { marketplace: 'sourceMarketplace', own: 'sourceOwn', it: 'sourceIt' }[i.source]
      return `<div class="mk-card${openId ? '' : ' mk-static'}"${openId ? ` tabindex="0" data-open="${esc(openId)}"` : ''}>` +
        `<div class="mk-card-top"><div class="mk-name" dir="ltr">${esc(i.name)}</div>` +
        `<span class="mk-card-end"><span class="mk-src">${esc(t(src))}</span>${button}</span></div>` +
        (desc ? `<div class="mk-desc" dir="auto">${esc(desc)}</div>` : '') +
        (foot ? `<div class="mk-foot">${foot}</div>` : '') +
        `</div>`
    }
    const list = (cards: string[], empty: string) => (cards.length ? cards.join('') : `<div class="mk-hint mk-empty-group">${esc(empty)}</div>`)
    const fromMarket = mine
      .filter((i) => i.source === 'marketplace')
      .map((i) => card(i, i.id, esc(t('idLabel', i.id ?? '')),
        `<button class="mk-act mk-danger" data-uninstall="${esc(i.name)}"${st.busy.has('uninstall:' + i.name) ? ' disabled' : ''}>${esc(t('uninstall'))}</button>`))
    const removeBtns = (name: string) =>
      st.busy.has('uninstall:' + name)
        ? spinner(t('removing'))
        : st.confirmRemove === name
          ? `<button class="mk-act mk-danger" data-remove="${esc(name)}">${esc(t('removeConfirm'))}</button><button class="mk-act mk-ghost" data-cancelremove>${esc(t('cancel'))}</button>`
          : `<button class="mk-act mk-danger" data-askremove="${esc(name)}">${esc(t('remove'))}</button>`
    const own = mine
      .filter((i) => i.source === 'own')
      .map((i) => card(i, i.publishedId, i.publishedId ? `<span class="mk-ok">${esc(t('publishedId', i.publishedId))}</span>` : '', removeBtns(i.name)))
    const it = mine.filter((i) => i.source === 'it').map((i) => card(i, null, esc(t('itNote')), ''))
    return (
      `<div class="mk-top">${refreshBtn(st.installedLoading)}</div>` +
      (st.installedError ? `<div class="mk-note mk-err" role="alert">${esc(t('hostError', st.installedError))}</div>` : '') +
      `<div class="mk-group">${esc(t('groupMarketplace'))}</div>${list(fromMarket, t('emptyMarketplace'))}` +
      `<div class="mk-group">${esc(t('groupOwn'))} <span class="mk-hint">${esc(t('groupOwnNote'))}</span></div>${list(own, t('emptyOwn', app))}` +
      `<div class="mk-group">${esc(t('groupIt'))}</div>${list(it, t('emptyIt'))}`
    )
  }

  function render(): void {
    const focused = document.activeElement as HTMLInputElement | null
    const keepFocus = focused && el.contains(focused) && focused.id ? focused.id : null
    const caret = keepFocus === 'mkQ' ? focused!.selectionStart : null
    const tabs = (['browse', 'installed'] as const)
      .map((k) => `<button type="button" role="tab" class="mk-tab" data-tab="${k}" aria-selected="${st.tab === k}">${esc(t(k === 'browse' ? 'tabBrowse' : 'tabInstalled'))}</button>`)
      .join('')
    const body = st.tab === 'installed' ? installedHtml() : st.detailId ? detailHtml() : browseHtml()
    el.innerHTML = `<div class="mk-tabs" role="tablist" aria-label="${esc(t('marketplace'))}">${tabs}</div><div class="mk-body">${body}</div>`
    if (keepFocus) {
      const again = el.querySelector<HTMLInputElement>('#' + keepFocus)
      if (again) {
        again.focus()
        if (caret !== null) again.setSelectionRange(caret, caret)
      }
    }
  }

  // ---- events ----

  function resetSearch(): void {
    st.detailId = null
    loadList()
  }

  el.addEventListener('click', (e) => {
    const target = e.target as HTMLElement
    const btn = target.closest<HTMLElement>('[data-tab],[data-tag],[data-install],[data-appf],[data-cat],[data-clear],[data-more],[data-retry],[data-retrydetail],[data-refresh],[data-sort],[data-back],[data-dtab],[data-dinstall],[data-duninstall],[data-uninstall],[data-filters],[data-askremove],[data-remove],[data-cancelremove],[data-open]')
    if (!btn || !el.contains(btn)) return
    const d = btn.dataset
    if (d.tab) {
      st.tab = d.tab as 'browse' | 'installed'
      st.detailId = null
      if (st.tab === 'installed') void refreshInstalled()
      render()
    } else if (d.tag !== undefined) {
      st.tab = 'browse'
      st.q = '#' + d.tag
      st.appF = app
      st.cats.clear()
      resetSearch()
    } else if (d.install) {
      const s = st.items.find((i) => i.id === d.install)
      if (s) void install(s, [app], false)
    } else if (d.appf) {
      st.appF = d.appf as OfficeApp | 'all'
      resetSearch()
    } else if (d.cat) {
      if (!st.cats.delete(d.cat)) st.cats.add(d.cat)
      resetSearch()
    } else if (d.clear !== undefined) {
      // Back to how the screen opens: this app's skills, no search, no category.
      st.q = ''
      st.appF = app
      st.cats.clear()
      resetSearch()
    } else if (d.more !== undefined) {
      void loadList(true)
    } else if (d.retry !== undefined || d.refresh !== undefined) {
      if (d.refresh !== undefined) st.spunAt = Date.now()
      if (st.tab === 'installed') {
        void refreshInstalled()
        render()
      } else refreshAll()
    } else if (d.filters !== undefined) {
      st.filtersOpen = !st.filtersOpen
      render()
    } else if (d.askremove) {
      st.confirmRemove = d.askremove
      render()
    } else if (d.cancelremove !== undefined) {
      st.confirmRemove = null
      render()
    } else if (d.remove) {
      void uninstall(d.remove, [app], null, true)
    } else if (d.retrydetail !== undefined && st.detailId) {
      void openDetail(st.detailId)
    } else if (d.sort) {
      st.sort = d.sort as Sort
      void loadList()
    } else if (d.back !== undefined) {
      // The list on screen is from before; ask the server again (it shows "can't reach" if it went away meanwhile).
      st.detailId = null
      void loadList()
    } else if (d.dtab) {
      st.dtab = d.dtab as 'instructions' | 'files'
      render()
    } else if (d.dinstall !== undefined && st.detail) {
      const s = st.detail
      const todo = [...st.dApps].filter((a) => ['install', 'replace'].includes(status(s, a)))
      void install(s, todo, todo.some((a) => status(s, a) === 'replace'))
    } else if (d.duninstall !== undefined && st.detail) {
      const s = st.detail
      void uninstall(s.name, [...st.dApps].filter((a) => status(s, a) === 'installed'), s.id)
    } else if (d.uninstall) {
      void uninstall(d.uninstall, [app], null)
    } else if (d.open) {
      void openDetail(d.open)
    }
  })

  el.addEventListener('keydown', (e) => {
    const card = (e.target as HTMLElement).closest<HTMLElement>('.mk-card')
    if (card && card.dataset.open && e.target === card && (e.key === 'Enter' || e.key === ' ')) {
      e.preventDefault()
      void openDetail(card.dataset.open!)
    }
  })

  el.addEventListener('input', (e) => {
    const input = e.target as HTMLInputElement
    if (input.id !== 'mkQ') return
    st.q = input.value
    clearTimeout(searchTimer)
    searchTimer = setTimeout(() => void loadList(), SEARCH_DEBOUNCE_MS)
  })

  el.addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement
    if (input.dataset.dapp) {
      const a = input.dataset.dapp as OfficeApp
      if (input.checked) st.dApps.add(a)
      else st.dApps.delete(a)
      render()
    }
  })

  return {
    show() {
      if (!started) {
        started = true
        render()
        void loadCategories()
        void loadList()
      } else {
        // Coming back to the screen: what is on the server may have changed, or it may have gone away. The list on
        // screen stays until the answer; a failed category load is tried again.
        void loadList()
        if (st.categories.length === 0) void loadCategories()
      }
      void refreshInstalled()
    },
    setLang(lang) {
      st.lang = lang
      if (started) render()
    },
  }
}

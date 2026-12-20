// The Marketplace screen: Browse (search, filters, cards), a skill's Detail page, and Installed. It talks to the skill
// server through marketplace-api.ts and to the add-in host (installs, uninstalls, the installed list) through `host`,
// so it knows nothing about WebView2. See marketplace.ts.md.
import { ApiError, fromBase64, makeApi, OFFICE_APPS, toBase64, type Category, type MarketplaceApi, type OfficeApp, type SkillDetail, type SkillSummary, type Sort } from './marketplace-api'
import { MARKET_STRINGS, mt, type MarketLang } from './marketplace-strings'

export type { OfficeApp } from './marketplace-api'

export type HostReply<T> = { ok: true; data: T } | { ok: false; code: string; error: string }

export interface InstalledSkillInfo {
  name: string
  app: OfficeApp
  source: 'marketplace' | 'own' | 'it'
  id: string | null
  server: string | null
  publishedId: string | null
  /** Own skills: how many earlier versions are kept, and whether a published skill's files differ from what was published. */
  versions?: number
  changed?: boolean
  /** From SKILL.md, so a skill made a moment ago has its description before the next New chat. */
  description?: string
  /** The next Restore undoes an earlier one. */
  undo?: boolean
}

/** A skill read from its local folder, for the Installed tab's Detail page. */
export interface LocalSkillDetail {
  name: string
  description: string
  argumentHint: string
  body: string
  files: Array<{ path: string; size: number }>
}

export interface MarketplaceHost {
  install(skill: { id: string; name: string; server: string; sha256: string; zipBase64: string; apps: OfficeApp[]; replace?: boolean }): Promise<HostReply<{ apps: OfficeApp[] }>>
  uninstall(name: string, apps: OfficeApp[]): Promise<HostReply<{ apps: OfficeApp[] }>>
  /** One of the user's own skill folders, to the Recycle Bin. */
  remove(name: string, apps: OfficeApp[]): Promise<HostReply<{ apps: OfficeApp[] }>>
  listInstalled(): Promise<HostReply<{ items: InstalledSkillInfo[] }>>
  /** Opens one of this app's skill folders in Explorer. */
  openFolder?(name: string): Promise<HostReply<{ name: string }>>
  /** Puts back the newest earlier version of one of your own skills. */
  restore?(name: string): Promise<HostReply<{ name: string; undone: boolean }>>
  /** One of this app's skills read from disk (instructions and file list). */
  readLocal?(name: string): Promise<HostReply<LocalSkillDetail>>
}

/** The user's own skill, packed by the host for upload. */
export interface PackedSkillInfo {
  name: string
  description: string
  files: Array<{ path: string; size: number }>
  zipBase64: string
  publishedId: string | null
}

/** Upload's host messages (PaneHostBase's skill-pick-folder, skill-pack, skill-check-zip, skill-mark-published). */
export interface UploadHost {
  /** null data: the user cancelled the dialog */
  pickFolder(): Promise<HostReply<PackedSkillInfo | null>>
  pack(name: string): Promise<HostReply<PackedSkillInfo>>
  checkZip(zipBase64: string): Promise<HostReply<PackedSkillInfo>>
  markPublished(name: string, id: string, server: string): Promise<HostReply<{ name: string }>>
  /** A folder dropped on the pick area (its DOM File); the host packs it from its real path. */
  packDropped?(file: File): Promise<HostReply<PackedSkillInfo>>
  /** The signed-in user's directory name, to fill in "Your name"; null when there is none. */
  whoami?(): Promise<HostReply<{ name: string | null }>>
}

export interface MarketplaceOptions {
  /** The skill server; omit when policy.json names none. Then there is only the Installed tab. */
  serverUrl?: string
  /** The Upload tab; omit when the policy says allowUpload: false. */
  upload?: UploadHost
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
// The skill server's own rules (validate.ts there), checked here first so the form can say what is wrong.
// The server's rule: letters of any script (Hebrew too), digits and hyphens.
const TAG = /^[\p{Ll}\p{Lo}\p{N}-]{2,32}$/u
const MAX_TAGS = 8
// A skill holds at most 10 MB of files (SkillPackage.MaxTotalBytes); the extra MB is room for the zip's own headers.
const MAX_ZIP_BYTES = 11 * 1024 * 1024

type Tab = 'browse' | 'installed' | 'upload'

interface UploadSource {
  fromFolder: boolean
  label: string
  skill?: PackedSkillInfo
  /** Drawn at render time, so a language change translates it. */
  error?: () => string
}

function freshUpload(app: OfficeApp, by = '') {
  return {
    src: null as UploadSource | null,
    checking: false,
    apps: new Set<OfficeApp>([app]),
    cats: new Set<string>(),
    tags: [] as string[],
    tagErr: '',
    by,
    err: '',
    busy: false,
    done: null as { id: string; name: string } | null,
  }
}

function esc(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!)
}

const compact = (n: number) => (n >= 1000 ? (n / 1000).toFixed(1).replace(/\.0$/, '') + 'k' : String(n))

export function mountMarketplace(el: HTMLElement, opts: MarketplaceOptions): MarketplaceView {
  const serverUrl = opts.serverUrl ?? ''
  const hasServer = serverUrl !== ''
  const api = opts.api ?? makeApi(serverUrl)
  const app = opts.app
  // The last tab the user used (this pane has its own browser storage per app). Browse needs a server; an unknown or
  // unavailable saved tab falls back to Browse with a server, or Installed without one. Upload is never restored.
  const TAB_KEY = 'opendocs.skills.tab'
  function startTab(): Tab {
    let saved: string | null = null
    try {
      saved = localStorage.getItem(TAB_KEY)
    } catch {
      // storage unavailable: use the default
    }
    if (saved === 'installed') return 'installed'
    return hasServer ? 'browse' : 'installed'
  }
  function saveTab(tab: Tab): void {
    if (tab === 'upload') return
    try {
      localStorage.setItem(TAB_KEY, tab)
    } catch {
      // not remembered, nothing else breaks
    }
  }

  const st = {
    lang: 'en' as MarketLang,
    tab: startTab(),
    up: freshUpload(opts.app),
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
    notice: null as null | { name: string; text: string },
    /** The Installed tab's search text and the sections the user folded. */
    iq: '',
    collapsed: new Set<string>(),
    /** A skill's Detail page built from its local files (Installed tab). */
    local: null as null | { name: string; state: 'loading' | 'ok' | 'error'; data?: LocalSkillDetail; error?: string },
    installedLoading: false,
    filtersOpen: false,
    /** When ↻ was last clicked: it turns once from then, across re-renders. */
    spunAt: 0,
    /** The Remove or Uninstall that was clicked once and now asks "are you sure" (Installed cards, or Detail). */
    confirm: null as { kind: 'remove' | 'uninstall' | 'detail'; name: string } | null,
    detailId: null as string | null,
    detail: null as SkillDetail | null,
    /** Why the Detail page could not load: the server is unreachable (shows Retry), the skill is gone, or a message. */
    detailError: null as { kind: 'offline' | 'gone' | 'other'; text: string } | null,
    dApps: new Set<OfficeApp>(),
    dtab: 'instructions' as 'instructions' | 'files',
    busy: new Set<string>(),
    /** per skill id: the line under its install button after the last install/uninstall. A string key with its apps,
     * translated when drawn (so a language change updates it), or the host's own error text. */
    note: new Map<string, { ok: true; key: string; apps: OfficeApp[] } | { ok: false; text: () => string }>(),
  }
  let started = false
  let listSeq = 0
  let detailSeq = 0
  let localSeq = 0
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
      st.installedError = hostText(reply)
    }
    render()
  }

  // fromLocal: the skill's name when the click came from the Installed tab; if the server has no page for it, its local page opens instead.
  async function openDetail(id: string, fromLocal?: string): Promise<void> {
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
      if (fromLocal) {
        st.tab = 'installed'
        st.detailId = null
        return void openLocal(fromLocal)
      }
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
      const reply = await opts.host.install({ id: s.id, name: s.name, server: serverUrl, sha256, zipBase64: toBase64(zip), apps, replace })
      if (reply.ok) {
        st.note.set(s.id, { ok: true, key: 'installedDone', apps: reply.data.apps })
        opts.onSkillsChanged()
        await refreshInstalled()
      } else {
        st.note.set(s.id, { ok: false, text: () => hostText(reply) })
      }
    } catch (e) {
      const text = e instanceof Error ? e.message : String(e)
      st.note.set(s.id, { ok: false, text: () => text })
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
    st.confirm = null
    render()
    try {
      const reply = await (own ? opts.host.remove(name, apps) : opts.host.uninstall(name, apps))
      if (reply.ok) {
        if (noteId) st.note.set(noteId, { ok: true, key: 'uninstalledDone', apps: reply.data.apps })
        opts.onSkillsChanged()
        if (st.local?.name === name) st.local = null // the skill is gone: back to the list
        await refreshInstalled()
      } else {
        if (noteId) st.note.set(noteId, { ok: false, text: () => hostText(reply) })
        else st.installedError = hostText(reply)
      }
    } finally {
      st.busy.delete(key)
      render()
    }
  }

  // ---- upload ----

  async function takeSource(fromFolder: boolean, label: string, get: () => Promise<HostReply<PackedSkillInfo | null>>): Promise<void> {
    const up = st.up
    up.checking = true
    up.err = ''
    render()
    const reply = await get()
    if (!reply.ok) {
      up.src = { fromFolder, label, error: () => hostText(reply) }
    } else if (reply.data) {
      const s = reply.data
      let error: (() => string) | undefined
      if (s.publishedId) {
        const id = s.publishedId
        error = () => t('alreadyPublished', id)
      } else {
        try {
          const taken = await api.list({ name: s.name, limit: 1 })
          const uploader = taken.items[0]?.uploader
          if (taken.total > 0) error = () => t('nameTaken', s.name, t('by', uploader ?? t('anonymous')))
        } catch {
          // Can't ask now: Publish still gets the server's own "name taken" answer.
        }
      }
      up.src = { fromFolder, label: label || s.name, skill: s, error }
    } // else: the user cancelled the dialog; keep what was picked before
    up.checking = false
    render()
  }

  async function takeZip(file: File): Promise<void> {
    if (!/\.zip$/i.test(file.name)) {
      st.up.src = { fromFolder: false, label: file.name, error: () => t('notZip') }
      render()
      return
    }
    // Checked before reading: a big archive dropped by mistake would fill the pane's memory and crash it.
    if (file.size > MAX_ZIP_BYTES) {
      st.up.src = { fromFolder: false, label: file.name, error: () => t('zipTooLarge') }
      render()
      return
    }
    const zipBase64 = toBase64(await file.arrayBuffer())
    await takeSource(false, file.name, () => opts.upload!.checkZip(zipBase64))
  }

  // Returns false (and says why) for a tag the server would refuse.
  function addTag(raw: string): boolean {
    const up = st.up
    const tag = raw.trim().toLowerCase().replace(/^#/, '').replace(/\s+/g, '-')
    up.tagErr = ''
    if (!tag || up.tags.includes(tag)) return true
    if (!TAG.test(tag)) up.tagErr = t('badTag')
    else if (up.tags.length >= MAX_TAGS) up.tagErr = t('tooManyTags')
    else up.tags.push(tag)
    return !up.tagErr
  }

  const serverIsDown = () => st.error?.code === 'timeout' || st.error?.code === 'unreachable'
  const publishBlocker = (): string => {
    const up = st.up
    if (serverIsDown()) return t('serverDown')
    if (!up.src?.skill || up.src.error) return t('needSkill')
    if (up.apps.size === 0) return t('needApp')
    if (up.cats.size === 0) return t('needCategory')
    return ''
  }

  async function publish(): Promise<void> {
    const up = st.up
    // A tag still in the box counts, as if Enter had been pressed.
    const pending = el.querySelector<HTMLInputElement>('#mkTag')?.value ?? ''
    if (pending && !addTag(pending)) return render()
    const s = up.src?.skill
    if (!s || publishBlocker()) return render()
    up.busy = true
    up.err = ''
    render()
    try {
      const res = await api.publish({
        zip: new Blob([fromBase64(s.zipBase64)], { type: 'application/zip' }),
        apps: OFFICE_APPS.filter((a) => up.apps.has(a)),
        categories: [...up.cats],
        tags: up.tags,
        uploader: up.by.trim(),
      })
      // A failed mark only costs the "Yours" badge: the skill is published either way.
      if (up.src!.fromFolder) await opts.upload!.markPublished(s.name, res.id, serverUrl)
      up.done = res
      void refreshInstalled()
      void loadList()
    } catch (e) {
      up.err = e instanceof Error ? e.message : String(e)
    }
    up.busy = false
    render()
  }

  // ---- rendering ----

  const badges =(apps: OfficeApp[]) =>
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
    return `<div class="mk-note${n.ok ? ' mk-ok' : ' mk-err'}" role="status">${esc(n.ok ? t(n.key, appList(n.apps)) : n.text())}</div>`
  }
  // A host refusal in the user's language: Hebrew has its own text per code; English keeps the host's message, which
  // names the skill and the limit.
  const hostText = (r: { code: string; error: string }) => (st.lang === 'he' && 'host_' + r.code in MARKET_STRINGS ? t('host_' + r.code) : r.error)
  // "Are you sure" under the card or the Detail box, so the buttons never squeeze the skill's name.
  const confirmHtml = (text: string, yesAttr: string, yesLabel: string) =>
    `<div class="mk-confirm" role="alert"><span>${esc(text)}</span><span class="mk-confirm-btns">` +
    `<button class="mk-act mk-danger" ${yesAttr}>${esc(yesLabel)}</button>` +
    `<button class="mk-act mk-ghost" data-cancelconfirm>${esc(t('cancel'))}</button></span></div>`
  // "Back" points the way the page reads: left in English, right in Hebrew.
  const backArrow = () => (st.lang === 'he' ? '&rarr;' : '&larr;')

  function offlineHtml(retryAttr = 'data-retry'): string {
    return `<div class="mk-empty"><b>${esc(t('offlineTitle'))}</b>${esc(t('offlineBody', serverUrl.replace(/^https?:\/\//, '')))}` +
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
      (st.confirm?.kind === 'detail' && st.confirm.name === s.name && removable.length
        ? confirmHtml(t('confirmUninstall', s.name, appList(removable)), 'data-dconfirm', uninstallLabel)
        : '') +
      `<div class="mk-hint mk-start">${esc(t('startWith'))} <code dir="ltr">/${esc(s.name)}${s.argumentHint ? ' ' + esc(s.argumentHint) : ''}</code></div>` +
      noteHtml(s.id) +
      `</div>` +
      `<div class="mk-subtabs" role="tablist">` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="instructions" aria-selected="${st.dtab === 'instructions'}">${esc(t('tabInstructions'))}</button>` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="files" aria-selected="${st.dtab === 'files'}">${esc(t('tabFiles', s.files.length + 1))}</button></div>` +
      (st.dtab === 'instructions' ? `<pre class="mk-fm" dir="ltr">${esc(fm)}</pre><div class="mk-md" dir="auto">${opts.renderMarkdown(s.body)}</div>` : files)
    )
  }

  // ---- the Installed tab, and a skill's local Detail page ----

  // What a Remove or Uninstall asks, in a strip under the card (or under the local Detail's buttons).
  function askHtml(i: InstalledSkillInfo): string {
    const c = st.confirm
    if (!c || c.name !== i.name || i.source === 'it') return ''
    if (c.kind === 'remove' && i.source === 'own') return confirmHtml(t('confirmRemove', i.name), `data-remove="${esc(i.name)}"`, t('removeConfirm'))
    if (c.kind === 'uninstall' && i.source === 'marketplace') return confirmHtml(t('confirmUninstall', i.name, app), `data-uninstall="${esc(i.name)}"`, t('uninstall'))
    return ''
  }

  // The buttons of one installed skill: Open folder, Upload (own skills), Remove or Uninstall. IT's has only Open folder.
  function skillButtons(i: InstalledSkillInfo): string {
    const busy = st.busy.has('uninstall:' + i.name)
    const folder = opts.host.openFolder ? `<button class="mk-act mk-ghost" data-folder="${esc(i.name)}">${esc(t('openFolder'))}</button>` : ''
    if (i.source === 'it') return folder
    if (busy) return folder + spinner(t('removing'))
    if (i.source === 'marketplace') return folder + `<button class="mk-act mk-danger" data-ask="uninstall:${esc(i.name)}">${esc(t('uninstall'))}</button>`
    const up = !i.publishedId && opts.upload ? `<button class="mk-act mk-up" data-upown="${esc(i.name)}">${esc(t('upload'))}</button>` : ''
    const restore = st.busy.has('restore:' + i.name)
      ? spinner(t('restoring'))
      : i.versions && opts.host.restore
        ? `<button class="mk-act mk-restore" data-restore="${esc(i.name)}" title="${esc(i.undo ? t('undoHint') : t('restoreHint', i.versions))}">${esc(t(i.undo ? 'undoRestore' : 'restore'))}</button>`
        : ''
    return folder + up + restore + `<button class="mk-act mk-danger" data-ask="remove:${esc(i.name)}">${esc(t('remove'))}</button>`
  }

  // What a Restore or Undo just did, shown under that skill's buttons until the next action.
  function noticeHtml(i: InstalledSkillInfo): string {
    return st.notice?.name === i.name ? `<div class="mk-note mk-ok" role="status">${esc(st.notice.text)}</div>` : ''
  }

  // The line under a skill's name: where it came from.
  function skillFoot(i: InstalledSkillInfo): string {
    if (i.source === 'marketplace') return esc(t('idLabel', i.id ?? ''))
    if (i.source === 'it') return esc(t('itNote'))
    return (i.publishedId ? `<div class="mk-ok">${esc(t('publishedId', i.publishedId))}</div>` : '') + (i.changed ? `<div class="mk-changed">${esc(t('changedShort'))}</div>` : '')
  }

  const SECTIONS: Array<{ key: InstalledSkillInfo['source']; title: string; hint?: string; empty: (a: OfficeApp) => string }> = [
    { key: 'marketplace', title: 'groupMarketplace', empty: () => t(hasServer ? 'emptyMarketplace' : 'emptyMarketplaceOffline') },
    { key: 'own', title: 'groupOwn', hint: 'groupOwnNote', empty: (a) => t('emptyOwn', a) },
    { key: 'it', title: 'groupIt', empty: () => t('emptyIt') },
  ]

  // The Installed tab: a search box and three collapsible sections (the source of a skill is its section, not a badge on
  // each card). A card opens the skill's Detail page: the server's when it has an id there and the server answers, else
  // the one built from the local files.
  function installedHtml(): string {
    if (st.local) return localHtml()
    const mine = st.installed.filter((i) => i.app === app)
    const words = st.iq.toLowerCase().split(/\s+/).filter(Boolean)
    const matches = (i: InstalledSkillInfo) => {
      const text = (i.name + ' ' + (i.description ?? opts.describe?.(i.name) ?? '')).toLowerCase()
      return words.every((w) => text.includes(w))
    }
    const card = (i: InstalledSkillInfo) => {
      const desc = i.description ?? opts.describe?.(i.name) ?? ''
      const foot = skillFoot(i)
      return `<div class="mk-card" tabindex="0" data-local="${esc(i.name)}"><div class="mk-name" dir="ltr">${esc(i.name)}</div>` +
        (desc ? `<div class="mk-desc" dir="auto">${esc(desc)}</div>` : '') +
        (foot ? `<div class="mk-foot">${foot}</div>` : '') +
        `<div class="mk-actions">${skillButtons(i)}</div>` + noticeHtml(i) + askHtml(i) + `</div>`
    }
    let shown = 0
    const sections = SECTIONS.map((sec) => {
      const all = mine.filter((i) => i.source === sec.key)
      const found = all.filter(matches)
      if (words.length && found.length === 0) return ''
      shown += found.length
      const open = !st.collapsed.has(sec.key)
      const head = `<button type="button" class="mk-sec" data-sec="${sec.key}" aria-expanded="${open}"${sec.hint ? ` title="${esc(t(sec.hint))}"` : ''}>` +
        `<span class="mk-caret" aria-hidden="true">${open ? '&#9662;' : '&#9656;'}</span><span>${esc(t(sec.title))}</span><span class="mk-sec-n">${found.length}</span></button>`
      const body = !open ? '' : found.length ? found.map(card).join('') : `<div class="mk-hint mk-empty-group">${esc(sec.empty(app))}</div>`
      return head + body
    }).join('')
    return (
      `<div class="mk-search"><input id="mkIQ" type="search" autocomplete="off" placeholder="${esc(t('searchInstalled'))}" aria-label="${esc(t('searchInstalled'))}" value="${esc(st.iq)}">${refreshBtn(st.installedLoading)}</div>` +
      (st.installedError ? `<div class="mk-note mk-err" role="alert">${esc(t('hostError', st.installedError))}</div>` : '') +
      sections +
      (words.length && shown === 0 ? `<div class="mk-empty"><b>${esc(t('noResultsTitle'))}</b></div>` : '')
    )
  }

  async function openLocal(name: string): Promise<void> {
    const seq = ++localSeq
    st.local = { name, state: 'loading' }
    st.dtab = 'instructions'
    render()
    el.scrollTop = 0
    const reply = opts.host.readLocal ? await opts.host.readLocal(name) : ({ ok: false, code: 'failed', error: 'not available' } as const)
    if (seq !== localSeq || !st.local) return // the user went back, or opened another one
    st.local = reply.ok ? { name, state: 'ok', data: reply.data } : { name, state: 'error', error: hostText(reply) }
    render()
  }

  function localHtml(): string {
    const L = st.local!
    const back = `<button type="button" class="mk-link mk-back" data-localback>${backArrow()} ${esc(t('back'))}</button>`
    if (L.state === 'loading') return back + `<div class="mk-empty">${esc(t('loading'))}</div>`
    if (L.state === 'error') return back + `<div class="mk-empty">${esc(t('hostError', L.error ?? ''))}</div>`
    const d = L.data!
    const info = st.installed.find((i) => i.app === app && i.name === L.name)
    const id = info?.source === 'marketplace' ? info.id : info?.publishedId
    const srcLine = !info ? '' : info.source === 'marketplace' ? t('localFromMarketplace', info.id ?? '') : info.source === 'it' ? t('itNote') : t('localOwn')
    const fm = `---\nname: ${d.name}\ndescription: ${d.description}${d.argumentHint ? '\nargument-hint: ' + d.argumentHint : ''}\n---`
    const files =
      `<div class="mk-list"><div class="mk-li"><span class="mk-mono">SKILL.md</span></div>` +
      d.files.map((f) => `<div class="mk-li"><span class="mk-mono">${esc(f.path)}</span><span class="mk-sub">${esc(t('kb', (f.size / 1024).toFixed(1)))}</span></div>`).join('') +
      `</div>`
    const market = hasServer && id && !serverIsDown() ? `<button class="mk-act mk-ghost" data-open="${esc(id)}">${esc(t('viewInMarketplace'))}</button>` : ''
    return (
      back +
      `<div class="mk-d-name" dir="ltr">${esc(d.name)}</div>` +
      (srcLine ? `<div class="mk-d-id">${esc(srcLine)}</div>` : '') +
      `<p class="mk-d-desc" dir="auto">${esc(d.description)}</p>` +
      (info?.changed ? `<div class="mk-hint mk-changed-long">${esc(t('changedSincePublished'))}</div>` : '') +
      `<div class="mk-box"><div class="mk-box-actions">${info ? skillButtons(info) : ''}${market}</div>` +
      (info ? noticeHtml(info) + askHtml(info) : '') +
      `<div class="mk-hint mk-start">${esc(t('startWith'))} <code dir="ltr">/${esc(d.name)}${d.argumentHint ? ' ' + esc(d.argumentHint) : ''}</code></div></div>` +
      `<div class="mk-subtabs" role="tablist">` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="instructions" aria-selected="${st.dtab === 'instructions'}">${esc(t('tabInstructions'))}</button>` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="files" aria-selected="${st.dtab === 'files'}">${esc(t('tabFiles', d.files.length + 1))}</button></div>` +
      (st.dtab === 'instructions' ? `<pre class="mk-fm" dir="ltr">${esc(fm)}</pre><div class="mk-md" dir="auto">${opts.renderMarkdown(d.body)}</div>` : files)
    )
  }

  function uploadHtml(): string {
    if (serverIsDown()) return offlineHtml() // the same screen as Browse: nothing to fill in while nothing can be published
    const up = st.up
    if (up.done) {
      return `<div class="mk-success"><b>${esc(t('publishedTitle', up.done.name))}</b>${esc(t('publishedBody', up.done.id, serverUrl.replace(/^https?:\/\//, '')))}</div>` +
        `<div class="mk-box-actions mk-after"><button class="mk-act mk-ghost" data-open="${esc(up.done.id)}">${esc(t('viewIt'))}</button>` +
        `<button class="mk-act mk-ghost" data-upagain>${esc(t('uploadAnother'))}</button></div>`
    }
    const s = up.src
    const change = `<button type="button" class="mk-link" data-upchange>${esc(t('change'))}</button>`
    const source = up.checking
      ? `<div class="mk-pick">${spinner(t('checking'))}</div>`
      : !s
        ? `<div class="mk-pick" id="mkDrop"><div class="mk-pick-big">${esc(t('pickPrompt'))}</div>` +
          `<button type="button" class="mk-act" data-pickfolder>${esc(t('chooseFolder'))}</button>` +
          `<div class="mk-hint mk-pick-or">${esc(t('orZip'))} <label class="mk-link" for="mkZip">${esc(t('chooseZip'))}</label>` +
          `<input id="mkZip" type="file" accept=".zip" hidden></div></div>`
        : `<div class="mk-prev${s.error ? ' mk-bad' : ''}"><div class="mk-prev-src"><span dir="ltr">${esc(s.label)}</span>${change}</div>` +
          (s.skill ? `<div class="mk-name" dir="ltr">${esc(s.skill.name)}</div><div class="mk-desc" dir="auto">${esc(s.skill.description)}</div>` +
            `<ul class="mk-files" dir="ltr"><li>SKILL.md</li>${s.skill.files.map((f) => `<li>${esc(f.path)}</li>`).join('')}</ul>` : '') +
          (s.error ? `<div class="mk-note mk-err">${esc(s.error())}</div>` : `<div class="mk-hint">${esc(t('nameFree'))}</div>`) +
          `</div>`
    const blocker = publishBlocker()
    return (
      `<div class="mk-warnbox">${esc(t('uploadWarning'))}</div>` +
      `<div class="mk-field"><span class="mk-lab">${esc(t('fieldSkill'))}</span>${source}</div>` +
      `<div class="mk-field"><span class="mk-lab">${esc(t('fieldApps'))}</span><div class="mk-checks">` +
      OFFICE_APPS.map((a) => `<label><input type="checkbox" data-upapp="${a}"${up.apps.has(a) ? ' checked' : ''}>${badges([a])} ${a}</label>`).join('') +
      `</div></div>` +
      `<div class="mk-field"><span class="mk-lab">${esc(t('fieldCategories'))}</span><div class="mk-chips mk-chips-tight">` +
      st.categories.map((c) => `<button type="button" class="mk-chip" data-upcat="${esc(c.id)}" aria-pressed="${up.cats.has(c.id)}">${esc(c[st.lang])}</button>`).join('') +
      `</div></div>` +
      `<div class="mk-field"><label class="mk-lab" for="mkTag">${esc(t('fieldTags'))} <span class="mk-hint">${esc(t('tagsHint'))}</span></label>` +
      `<input id="mkTag" class="mk-input" type="text" autocomplete="off" dir="auto">` +
      (up.tags.length
        ? `<div class="mk-tchips">${up.tags.map((tg) => `<span class="mk-tchip"><bdi>#${esc(tg)}</bdi><button type="button" data-untag="${esc(tg)}" aria-label="${esc(t('removeTag', tg))}">&times;</button></span>`).join('')}</div>`
        : '') +
      (up.tagErr ? `<div class="mk-note mk-err">${esc(up.tagErr)}</div>` : '') + `</div>` +
      `<div class="mk-field"><label class="mk-lab" for="mkBy">${esc(t('fieldName'))} <span class="mk-hint">${esc(t('nameHint'))}</span></label>` +
      `<input id="mkBy" class="mk-input" type="text" maxlength="64" dir="auto" value="${esc(up.by)}"></div>` +
      (up.err ? `<div class="mk-note mk-err" role="alert">${esc(up.err)}</div>` : '') +
      (up.busy
        ? spinner(t('publishing'))
        : `<button class="mk-act${blocker ? ' mk-off' : ''}" data-publish${blocker ? ` disabled title="${esc(blocker)}"` : ''}>${esc(t('publish'))}</button>`)
    )
  }

  function render(): void {
    const focused = document.activeElement as HTMLInputElement | null
    const keepFocus = focused && el.contains(focused) && focused.id ? focused.id : null
    const caret = keepFocus && focused!.type !== 'checkbox' && focused!.type !== 'file' ? focused!.selectionStart : null
    const tabNames: Array<[Tab, string]> = hasServer ? [['browse', 'tabBrowse'], ['installed', 'tabInstalled']] : [['installed', 'tabInstalled']]
    if (opts.upload && hasServer) tabNames.push(['upload', 'tabUpload'])
    const tabs = tabNames
      .map(([k, label]) => `<button type="button" role="tab" class="mk-tab" data-tab="${k}" aria-selected="${st.tab === k}">${esc(t(label))}</button>`)
      .join('')
    const body = st.tab === 'installed' ? installedHtml() : st.tab === 'upload' ? uploadHtml() : st.detailId ? detailHtml() : browseHtml()
    el.innerHTML = `<div class="mk-tabs" role="tablist" aria-label="${esc(t('marketplace'))}">${tabs}</div><div class="mk-body">${body}</div>`
    if (keepFocus) {
      const again = el.querySelector<HTMLInputElement>('#' + keepFocus)
      if (again) {
        again.focus()
        if (caret !== null && caret !== undefined) again.setSelectionRange(caret, caret)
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
    const btn = target.closest<HTMLElement>('[data-tab],[data-tag],[data-install],[data-appf],[data-cat],[data-clear],[data-more],[data-retry],[data-retrydetail],[data-refresh],[data-sort],[data-back],[data-dtab],[data-dinstall],[data-duninstall],[data-uninstall],[data-filters],[data-ask],[data-remove],[data-cancelconfirm],[data-dconfirm],[data-open],[data-pickfolder],[data-upchange],[data-upcat],[data-untag],[data-publish],[data-upagain],[data-upown],[data-folder],[data-local],[data-localback],[data-sec],[data-restore]')
    if (!btn || !el.contains(btn)) return
    if ((btn.dataset.open || btn.dataset.local) && target.closest('.mk-confirm')) return // a click on the question itself opens nothing
    const d = btn.dataset
    const up = st.up
    if (d.localback !== undefined || d.local || d.tab) st.notice = null
    if (d.localback !== undefined) {
      localSeq++
      st.local = null
      st.confirm = null
      render()
    } else if (d.sec) {
      if (!st.collapsed.delete(d.sec)) st.collapsed.add(d.sec)
      render()
    } else if (d.local) {
      const i = st.installed.find((x) => x.app === app && x.name === d.local)
      // A marketplace install opens the server's page (it has the downloads and the author); your own skill opens its local page first,
      // which can go on to the server's page once it is published.
      const id = i?.source === 'marketplace' ? i.id : null
      if (hasServer && id && !serverIsDown()) void openDetail(id, d.local)
      else void openLocal(d.local)
    } else if (d.restore) {
      const name = d.restore
      st.notice = null
      st.busy.add('restore:' + name)
      render()
      void opts.host.restore?.(name).then(async (r) => {
        st.busy.delete('restore:' + name)
        if (r.ok) {
          opts.onSkillsChanged()
          st.notice = { name, text: t(r.data.undone ? 'undoneNotice' : 'restoredNotice', name) }
        } else st.installedError = hostText(r)
        await refreshInstalled()
        if (st.local) await openLocal(st.local.name) // the files changed: read them again
      })
    } else if (d.folder) {
      void opts.host.openFolder?.(d.folder).then((r) => {
        if (!r.ok) {
          st.installedError = hostText(r)
          render()
        }
      })
    } else if (d.pickfolder !== undefined) {
      void takeSource(true, '', opts.upload!.pickFolder)
    } else if (d.upchange !== undefined) {
      up.src = null
      render()
    } else if (d.upcat) {
      if (!up.cats.delete(d.upcat)) up.cats.add(d.upcat)
      render()
    } else if (d.untag) {
      up.tags = up.tags.filter((tg) => tg !== d.untag)
      up.tagErr = ''
      render()
    } else if (d.publish !== undefined) {
      void publish()
    } else if (d.upagain !== undefined) {
      st.up = freshUpload(app, up.by)
      render()
    } else if (d.upown) {
      const name = d.upown
      st.tab = 'upload'
      st.up = freshUpload(app, up.by)
      void takeSource(true, name, () => opts.upload!.pack(name))
    } else if (d.tab) {
      st.tab = d.tab as Tab
      saveTab(st.tab)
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
    } else if (d.ask) {
      const [kind, name] = d.ask.split(':') as ['remove' | 'uninstall', string]
      st.confirm = { kind, name }
      render()
    } else if (d.cancelconfirm !== undefined) {
      st.confirm = null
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
      st.confirm = { kind: 'detail', name: st.detail.name }
      render()
    } else if (d.dconfirm !== undefined && st.detail) {
      const s = st.detail
      void uninstall(s.name, [...st.dApps].filter((a) => status(s, a) === 'installed'), s.id)
    } else if (d.uninstall) {
      void uninstall(d.uninstall, [app], null)
    } else if (d.open) {
      void openDetail(d.open)
    }
  })

  el.addEventListener('keydown', (e) => {
    const input = e.target as HTMLInputElement
    if (input.id === 'mkTag' && (e.key === 'Enter' || e.key === ',')) {
      e.preventDefault()
      if (addTag(input.value)) input.value = ''
      const kept = input.value
      render()
      el.querySelector<HTMLInputElement>('#mkTag')!.value = kept
      return
    }
    if (input.id === 'mkTag' && e.key === 'Backspace' && input.value === '' && st.up.tags.length) {
      st.up.tags.pop()
      render()
      return
    }
    const card = (e.target as HTMLElement).closest<HTMLElement>('.mk-card')
    if (card && card.dataset.open && e.target === card && (e.key === 'Enter' || e.key === ' ')) {
      e.preventDefault()
      void openDetail(card.dataset.open!)
    } else if (card && card.dataset.local && e.target === card && (e.key === 'Enter' || e.key === ' ')) {
      e.preventDefault()
      card.click() // an Installed card: the same choice as a click (server page or local page)
    }
  })

  el.addEventListener('input', (e) => {
    const input = e.target as HTMLInputElement
    if (input.id === 'mkBy') st.up.by = input.value
    if (input.id === 'mkIQ') {
      st.iq = input.value
      render()
      return
    }
    if (input.id !== 'mkQ') return
    st.q = input.value
    clearTimeout(searchTimer)
    searchTimer = setTimeout(() => void loadList(), SEARCH_DEBOUNCE_MS)
  })

  el.addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement
    if (input.dataset.dapp || input.dataset.upapp) {
      const set = input.dataset.dapp ? st.dApps : st.up.apps
      const a = (input.dataset.dapp ?? input.dataset.upapp) as OfficeApp
      if (input.checked) set.add(a)
      else set.delete(a)
      render()
    } else if (input.id === 'mkZip' && input.files?.[0]) {
      void takeZip(input.files[0])
    }
  })

  // A .zip dropped on the Upload tab's pick area. Every drop on the screen is cancelled, not just that one: WebView2's
  // default for a file dropped elsewhere is to navigate to it, which would throw the whole pane away.
  el.addEventListener('dragover', (e) => {
    e.preventDefault()
    ;(e.target as HTMLElement).closest('#mkDrop')?.classList.add('mk-over')
  })
  el.addEventListener('dragleave', (e) => (e.target as HTMLElement).closest('#mkDrop')?.classList.remove('mk-over'))
  el.addEventListener('drop', (e) => {
    e.preventDefault()
    if (!(e.target as HTMLElement).closest('#mkDrop')) return
    const file = e.dataTransfer?.files[0]
    if (!file) return
    // A .zip is read here. Anything else (a folder shows up as a File too) goes to the host, which reads it from the
    // path WebView2 hands over with the File. Not getAsFileSystemHandle: calling it crashed the pane in Office.
    if (/\.zip$/i.test(file.name) || !opts.upload?.packDropped) void takeZip(file)
    else void takeSource(true, file.name, () => opts.upload!.packDropped!(file))
  })

  return {
    show() {
      if (!started) {
        started = true
        render()
        if (!hasServer) return void refreshInstalled()
        // "Your name" starts as the user's directory name, unless they have typed one meanwhile.
        void opts.upload?.whoami?.().then((r) => {
          if (r.ok && r.data.name && !st.up.by) {
            st.up.by = r.data.name
            render()
          }
        })
        void loadCategories()
        void loadList()
      } else {
        // Coming back to the screen: what is on the server may have changed, or it may have gone away. The list on
        // screen stays until the answer; a failed category load is tried again.
        if (hasServer) {
          void loadList()
          if (st.categories.length === 0) void loadCategories()
        }
      }
      void refreshInstalled()
    },
    setLang(lang) {
      st.lang = lang
      if (started) render()
    },
  }
}

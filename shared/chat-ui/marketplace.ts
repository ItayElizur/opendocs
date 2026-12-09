// The Marketplace screen: Browse (search, filters, cards), a skill's Detail page, and Installed. It talks to the skill
// server through marketplace-api.ts and to the add-in host (installs, uninstalls, the installed list) through `host`,
// so it knows nothing about WebView2. See marketplace.ts.md.
import { ApiError, fromBase64, makeApi, OFFICE_APPS, toBase64, type Category, type MarketplaceApi, type OfficeApp, type SkillDetail, type SkillSummary, type Sort } from './marketplace-api'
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
  listInstalled(): Promise<HostReply<{ items: InstalledSkillInfo[] }>>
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
}

export interface MarketplaceOptions {
  serverUrl: string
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
const TAG = /^[a-z0-9-]{2,32}$/
const MAX_TAGS = 8

type Tab = 'browse' | 'installed' | 'upload'

interface UploadSource {
  fromFolder: boolean
  label: string
  skill?: PackedSkillInfo
  error?: string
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
  const api = opts.api ?? makeApi(opts.serverUrl)
  const app = opts.app
  const st = {
    lang: 'en' as MarketLang,
    tab: 'browse' as Tab,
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
    detailId: null as string | null,
    detail: null as SkillDetail | null,
    detailError: '',
    dApps: new Set<OfficeApp>(),
    dtab: 'instructions' as 'instructions' | 'files',
    busy: new Set<string>(),
    /** per skill id: the line under its install button after the last install/uninstall (ok or not) */
    note: new Map<string, { ok: boolean; text: string }>(),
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
    const raw = st.q.trim()
    const tag = raw.startsWith('#') ? raw.slice(1).trim().toLowerCase() : ''
    try {
      const page = await api.list({
        q: tag || raw.startsWith('#') ? undefined : raw || undefined,
        tag: tag || undefined,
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
    const reply = await opts.host.listInstalled()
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
    st.detailError = ''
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
      st.detailError = e instanceof ApiError && e.status === 404 ? t('notFound') : e instanceof ApiError ? e.message : String(e)
    }
    render()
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
        st.note.set(s.id, { ok: true, text: t('installedDone', appList(reply.data.apps)) })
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
  async function uninstall(name: string, apps: OfficeApp[], noteId: string | null): Promise<void> {
    const key = 'uninstall:' + name
    if (st.busy.has(key)) return
    st.busy.add(key)
    render()
    try {
      const reply = await opts.host.uninstall(name, apps)
      if (reply.ok) {
        if (noteId) st.note.set(noteId, { ok: true, text: t('uninstalledDone', appList(reply.data.apps)) })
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

  // ---- upload ----

  async function takeSource(fromFolder: boolean, label: string, get: () => Promise<HostReply<PackedSkillInfo | null>>): Promise<void> {
    const up = st.up
    up.checking = true
    up.err = ''
    render()
    const reply = await get()
    if (!reply.ok) {
      up.src = { fromFolder, label, error: reply.error }
    } else if (reply.data) {
      const s = reply.data
      let error: string | undefined
      if (s.publishedId) {
        error = t('alreadyPublished', s.publishedId)
      } else {
        try {
          const taken = await api.list({ name: s.name, limit: 1 })
          if (taken.total > 0) error = t('nameTaken', s.name, t('by', taken.items[0]?.uploader ?? t('anonymous')))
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
      st.up.src = { fromFolder: false, label: file.name, error: t('notZip') }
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

  const publishBlocker = (): string => {
    const up = st.up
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
      if (up.src!.fromFolder) await opts.upload!.markPublished(s.name, res.id, opts.serverUrl)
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
    return n ? `<div class="mk-note${n.ok ? ' mk-ok' : ' mk-err'}" role="status">${esc(n.text)}</div>` : ''
  }

  function offlineHtml(): string {
    return `<div class="mk-empty"><b>${esc(t('offlineTitle'))}</b>${esc(t('offlineBody', opts.serverUrl.replace(/^https?:\/\//, '')))}` +
      `<br><br><button class="mk-act mk-ghost" data-retry>${esc(t('retry'))}</button></div>`
  }

  function browseHtml(): string {
    const appChips = (['all', ...OFFICE_APPS] as const)
      .map((a) => `<button type="button" class="mk-chip" data-appf="${a}" aria-pressed="${st.appF === a}">${a === 'all' ? esc(t('allApps')) : badges([a]) + a}</button>`)
      .join('')
    const catChips = st.categories
      .map((c) => `<button type="button" class="mk-chip" data-cat="${esc(c.id)}" aria-pressed="${st.cats.has(c.id)}">${esc(c[st.lang])}</button>`)
      .join('')
    const filtered = st.q.trim() !== '' || st.cats.size > 0 || st.appF !== 'all'
    const sortOpts = (['downloads', 'newest', 'name'] as const)
      .map((s) => `<option value="${s}"${st.sort === s ? ' selected' : ''}>${esc(t('sort' + s[0]!.toUpperCase() + s.slice(1)))}</option>`)
      .join('')
    const head =
      `<div class="mk-search"><input id="mkQ" type="search" autocomplete="off" placeholder="${esc(t('searchPlaceholder'))}" aria-label="${esc(t('searchPlaceholder'))}" value="${esc(st.q)}"></div>` +
      `<div class="mk-chips">${appChips}</div>` +
      (catChips ? `<div class="mk-chips">${catChips}</div>` : '')
    if (st.error) return head + offlineHtml()
    const countText = st.loading && st.items.length === 0 ? t('loading') : st.total === 1 ? t('count1') : t('countN', st.total)
    const row =
      `<div class="mk-row"><span>${esc(countText)}${filtered ? ` · <button type="button" class="mk-link" data-clear>${esc(t('clearFilters'))}</button>` : ''}</span>` +
      `<select id="mkSort" aria-label="${esc(t('sortLabel'))}">${sortOpts}</select></div>`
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
    const back = `<button type="button" class="mk-link mk-back" data-back>&larr; ${esc(t('back'))}</button>`
    if (st.detailError) return back + `<div class="mk-empty">${esc(st.detailError)}</div>`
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
    const removable = s.apps.filter((a) => status(s, a) === 'installed')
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
      `<div class="mk-box-actions">${installBtn}${removable.length && !st.busy.has(s.id) ? `<button class="mk-act mk-danger" data-duninstall>${esc(t('uninstall'))}</button>` : ''}</div>` +
      `<div class="mk-hint mk-start">${esc(t('startWith'))} <code dir="ltr">/${esc(s.name)}${s.argumentHint ? ' ' + esc(s.argumentHint) : ''}</code></div>` +
      noteHtml(s.id) +
      `</div>` +
      `<div class="mk-subtabs" role="tablist">` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="instructions" aria-selected="${st.dtab === 'instructions'}">${esc(t('tabInstructions'))}</button>` +
      `<button type="button" role="tab" class="mk-tab" data-dtab="files" aria-selected="${st.dtab === 'files'}">${esc(t('tabFiles', s.files.length + 1))}</button></div>` +
      (st.dtab === 'instructions' ? `<pre class="mk-fm" dir="ltr">${esc(fm)}</pre><div class="mk-md" dir="auto">${opts.renderMarkdown(s.body)}</div>` : files)
    )
  }

  function installedHtml(): string {
    const mine = st.installed.filter((i) => i.app === app)
    const row = (name: string, sub: string, right: string) =>
      `<div class="mk-li"><div><div class="mk-li-name" dir="ltr">${esc(name)}</div><div class="mk-sub">${sub}</div></div><div class="mk-li-btns">${right}</div></div>`
    const list = (rows: string[], empty: string) => (rows.length ? `<div class="mk-list">${rows.join('')}</div>` : `<div class="mk-hint">${esc(empty)}</div>`)
    const fromMarket = mine
      .filter((i) => i.source === 'marketplace')
      .map((i) => row(i.name, esc(t('idLabel', i.id ?? '')), `<button class="mk-act mk-ghost" data-open="${esc(i.id ?? '')}">${esc(t('open'))}</button><button class="mk-act mk-danger" data-uninstall="${esc(i.name)}"${st.busy.has('uninstall:' + i.name) ? ' disabled' : ''}>${esc(t('uninstall'))}</button>`))
    const own = mine
      .filter((i) => i.source === 'own')
      .map((i) => {
        const desc = esc(opts.describe?.(i.name) ?? '')
        const pub = i.publishedId ? `${desc ? ' · ' : ''}<span class="mk-ok">${esc(t('publishedId', i.publishedId))}</span>` : ''
        const right = i.publishedId
          ? `<button class="mk-act mk-ghost" data-open="${esc(i.publishedId)}">${esc(t('open'))}</button>`
          : opts.upload ? `<button class="mk-act mk-ghost" data-upown="${esc(i.name)}">${esc(t('upload'))}</button>` : ''
        return row(i.name, desc + pub, right)
      })
    const it = mine.filter((i) => i.source === 'it').map((i) => row(i.name, esc(t('itNote')), `<span class="mk-src">IT</span>`))
    return (
      (st.installedError ? `<div class="mk-note mk-err" role="alert">${esc(t('hostError', st.installedError))}</div>` : '') +
      `<div class="mk-group">${esc(t('groupMarketplace'))}</div>${list(fromMarket, t('emptyMarketplace'))}` +
      `<div class="mk-group">${esc(t('groupOwn'))} <span class="mk-hint">${esc(t('groupOwnNote'))}</span></div>${list(own, t('emptyOwn', app))}` +
      `<div class="mk-group">${esc(t('groupIt'))}</div>${list(it, t('emptyIt'))}`
    )
  }

  function uploadHtml(): string {
    const up = st.up
    if (up.done) {
      return `<div class="mk-success"><b>${esc(t('publishedTitle', up.done.name))}</b>${esc(t('publishedBody', up.done.id, opts.serverUrl.replace(/^https?:\/\//, '')))}</div>` +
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
          (s.error ? `<div class="mk-note mk-err">${esc(s.error)}</div>` : `<div class="mk-hint">${esc(t('nameFree'))}</div>`) +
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
      `<div class="mk-tagbox">${up.tags.map((tg) => `<span class="mk-tchip">#${esc(tg)}<button type="button" data-untag="${esc(tg)}" aria-label="${esc(t('removeTag', tg))}">&times;</button></span>`).join('')}` +
      `<input id="mkTag" type="text" autocomplete="off" dir="ltr"></div>` +
      (up.tagErr ? `<div class="mk-note mk-err">${esc(up.tagErr)}</div>` : '') + `</div>` +
      `<div class="mk-field"><label class="mk-lab" for="mkBy">${esc(t('fieldName'))} <span class="mk-hint">${esc(t('nameHint'))}</span></label>` +
      `<input id="mkBy" class="mk-input" type="text" maxlength="64" value="${esc(up.by)}"></div>` +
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
    const tabNames: Array<[Tab, string]> = [['browse', 'tabBrowse'], ['installed', 'tabInstalled']]
    if (opts.upload) tabNames.push(['upload', 'tabUpload'])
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
    const btn = target.closest<HTMLElement>('[data-tab],[data-tag],[data-install],[data-appf],[data-cat],[data-clear],[data-more],[data-retry],[data-back],[data-dtab],[data-dinstall],[data-duninstall],[data-uninstall],[data-open],[data-pickfolder],[data-upchange],[data-upcat],[data-untag],[data-publish],[data-upagain],[data-upown]')
    if (!btn || !el.contains(btn)) return
    const d = btn.dataset
    const up = st.up
    if (d.pickfolder !== undefined) {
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
      st.detailId = null
      if (st.tab === 'installed') void refreshInstalled()
      render()
    } else if (d.tag !== undefined) {
      st.tab = 'browse'
      st.q = '#' + d.tag
      st.appF = 'all'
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
      st.q = ''
      st.appF = 'all'
      st.cats.clear()
      resetSearch()
    } else if (d.more !== undefined) {
      void loadList(true)
    } else if (d.retry !== undefined) {
      if (st.categories.length === 0) void loadCategories()
      void loadList()
    } else if (d.back !== undefined) {
      st.detailId = null
      render()
    } else if (d.dtab) {
      st.dtab = d.dtab as 'instructions' | 'files'
      render()
    } else if (d.dinstall !== undefined && st.detail) {
      const s = st.detail
      const todo = [...st.dApps].filter((a) => ['install', 'replace'].includes(status(s, a)))
      void install(s, todo, todo.some((a) => status(s, a) === 'replace'))
    } else if (d.duninstall !== undefined && st.detail) {
      const s = st.detail
      void uninstall(s.name, s.apps.filter((a) => status(s, a) === 'installed'), s.id)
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
    if (card && e.target === card && (e.key === 'Enter' || e.key === ' ')) {
      e.preventDefault()
      void openDetail(card.dataset.open!)
    }
  })

  el.addEventListener('input', (e) => {
    const input = e.target as HTMLInputElement
    if (input.id === 'mkBy') st.up.by = input.value
    if (input.id !== 'mkQ') return
    st.q = input.value
    clearTimeout(searchTimer)
    searchTimer = setTimeout(() => void loadList(), SEARCH_DEBOUNCE_MS)
  })

  el.addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement
    if (input.id === 'mkSort') {
      st.sort = input.value as Sort
      void loadList()
    } else if (input.dataset.dapp || input.dataset.upapp) {
      const set = input.dataset.dapp ? st.dApps : st.up.apps
      const a = (input.dataset.dapp ?? input.dataset.upapp) as OfficeApp
      if (input.checked) set.add(a)
      else set.delete(a)
      render()
    } else if (input.id === 'mkZip' && input.files?.[0]) {
      void takeZip(input.files[0])
    }
  })

  // A .zip dropped on the Upload tab's pick area.
  el.addEventListener('dragover', (e) => {
    const drop = (e.target as HTMLElement).closest('#mkDrop')
    if (!drop) return
    e.preventDefault()
    drop.classList.add('mk-over')
  })
  el.addEventListener('dragleave', (e) => (e.target as HTMLElement).closest('#mkDrop')?.classList.remove('mk-over'))
  el.addEventListener('drop', (e) => {
    if (!(e.target as HTMLElement).closest('#mkDrop')) return
    e.preventDefault()
    const file = e.dataTransfer?.files[0]
    if (file) void takeZip(file)
  })

  return {
    show() {
      if (!started) {
        started = true
        render()
        void loadCategories()
        void loadList()
      } else if (st.categories.length === 0) {
        // The first load failed (or the server was down): try again each time the screen opens.
        void loadCategories()
      }
      void refreshInstalled()
    },
    setLang(lang) {
      st.lang = lang
      if (started) render()
    },
  }
}

// The skill server's HTTP API (github.com/ItayElizur/opendocs-skill-server). The only file that knows its URLs.

export type OfficeApp = 'Word' | 'Excel' | 'PowerPoint' | 'Outlook'
export const OFFICE_APPS: OfficeApp[] = ['Word', 'Excel', 'PowerPoint', 'Outlook']

export interface Category { id: string; en: string; he: string }

export interface SkillSummary {
  id: string
  name: string
  description: string
  apps: OfficeApp[]
  categories: string[]
  tags: string[]
  downloads: number
  createdAt: string
  uploader: string | null
}

export interface SkillDetail extends SkillSummary {
  argumentHint: string
  body: string
  files: Array<{ path: string; size: number }>
  sha256: string
}

export type Sort = 'downloads' | 'newest' | 'name'

export interface SkillQuery {
  q?: string
  /** Any of these tags (the server ORs them). */
  tags?: string[]
  apps?: OfficeApp[]
  categories?: string[]
  name?: string
  sort?: Sort
  offset?: number
  limit?: number
}

/** A failed call: `code` is the server's error code, or 'unreachable' / 'timeout' when there was no answer. */
export class ApiError extends Error {
  constructor(readonly code: string, message: string, readonly status = 0) {
    super(message)
  }
}

export const TIMEOUT_MS = 10_000
export const PAGE_SIZE = 20

export interface MarketplaceApi {
  categories(): Promise<Category[]>
  list(query: SkillQuery): Promise<{ total: number; items: SkillSummary[] }>
  get(id: string): Promise<SkillDetail>
  /** The skill's zip and its sha256 (the X-Skill-Sha256 header). Counts a download. */
  archive(id: string): Promise<{ zip: ArrayBuffer; sha256: string }>
  publish(form: { zip: Blob; apps: OfficeApp[]; categories: string[]; tags: string[]; uploader: string }): Promise<{ id: string; name: string }>
}

export function makeApi(baseUrl: string, fetchFn: typeof fetch = (...a) => fetch(...a)): MarketplaceApi {
  const api = baseUrl.replace(/\/+$/, '') + '/api/v1'

  async function call(path: string, init?: RequestInit): Promise<Response> {
    const ctl = new AbortController()
    const timer = setTimeout(() => ctl.abort(), TIMEOUT_MS)
    let res: Response
    try {
      res = await fetchFn(api + path, { ...init, signal: ctl.signal })
    } catch (e) {
      throw ctl.signal.aborted ? new ApiError('timeout', 'The skill server did not answer in time.') : new ApiError('unreachable', String((e as Error)?.message ?? e))
    } finally {
      clearTimeout(timer)
    }
    if (!res.ok) {
      let body: { error?: string; message?: string } = {}
      try { body = await res.json() } catch { /* not JSON: keep the status */ }
      throw new ApiError(body.error ?? 'http_' + res.status, body.message ?? `The skill server answered ${res.status}.`, res.status)
    }
    return res
  }
  const json = async <T>(path: string, init?: RequestInit) => (await call(path, init)).json() as Promise<T>

  return {
    categories: () => json<Category[]>('/categories'),
    list(q) {
      const p = new URLSearchParams()
      if (q.q) p.set('q', q.q)
      for (const t of q.tags ?? []) p.append('tag', t)
      if (q.name) p.set('name', q.name)
      for (const a of q.apps ?? []) p.append('app', a)
      for (const c of q.categories ?? []) p.append('category', c)
      p.set('sort', q.sort ?? 'downloads')
      p.set('limit', String(q.limit ?? PAGE_SIZE))
      p.set('offset', String(q.offset ?? 0))
      return json('/skills?' + p.toString())
    },
    get: (id) => json<SkillDetail>('/skills/' + encodeURIComponent(id)),
    async archive(id) {
      const res = await call('/skills/' + encodeURIComponent(id) + '/archive')
      return { zip: await res.arrayBuffer(), sha256: res.headers.get('X-Skill-Sha256') ?? '' }
    },
    publish(form) {
      const body = new FormData()
      body.append('apps', form.apps.join(','))
      body.append('categories', form.categories.join(','))
      body.append('tags', form.tags.join(','))
      body.append('uploader', form.uploader)
      body.append('archive', form.zip, 'skill.zip')
      return json('/skills', { method: 'POST', body })
    },
  }
}

/** Base64 of a binary buffer, in slices so a 10 MB skill doesn't overflow the call stack. */
export function toBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf)
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(bin)
}

export function fromBase64(b64: string): Uint8Array<ArrayBuffer> {
  const bin = atob(b64)
  const bytes = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
  return bytes
}

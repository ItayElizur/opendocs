import type { EditingMode } from './chat-ui'

// Pure logic behind the "!" direct-call palette: which text opens it, how the
// tool list filters, what a signature looks like, and whether typed arguments
// fit the tool's schema. No DOM here so it can be unit-tested; chat-ui.ts owns
// the popup and the keyboard.

export interface PaletteTool {
  name: string
  label: { en: string; he: string }
  description: { en: string; he: string }
  /** JSON Schema (object) the model reads; the source of the signature. */
  inputSchema?: Record<string, unknown> | undefined
  /** Lowest editing mode that offers this tool to the model. */
  minMode?: EditingMode | undefined
}

export interface SchemaParam {
  name: string
  type: string
  required: boolean
  enumValues?: string[]
  description?: string
}

export interface PaletteSkill {
  name: string
  description: string
  argumentHint: string
}

export type PaletteState =
  | { kind: 'off' }
  | { kind: 'menu'; query: string }
  | { kind: 'skills'; query: string }
  | { kind: 'signature'; name: string; argsText: string }

/** The palette is for a message that starts with "!", so "wow!" never opens it. */
export function paletteState(text: string): PaletteState {
  if (!text.startsWith('!')) return { kind: 'off' }
  const open = text.indexOf('(')
  if (open < 0) return /^!\S*$/.test(text) ? { kind: 'menu', query: text.slice(1) } : { kind: 'off' }
  const name = text.slice(1, open).trim()
  if (!/^[A-Za-z_]\w*$/.test(name)) return { kind: 'off' }
  return { kind: 'signature', name, argsText: text.slice(open + 1) }
}

/** The "/word" under the caret, when it starts the message or follows whitespace: the text from "/" to the caret is the query. */
export interface SkillToken { query: string; start: number; end: number }
export function skillTokenAt(text: string, caret: number): SkillToken | null {
  let start = caret
  while (start > 0 && !/\s/.test(text[start - 1]!)) start--
  if (text[start] !== '/') return null
  let end = caret
  while (end < text.length && !/\s/.test(text[end]!)) end++
  const query = text.slice(start + 1, caret)
  return /^[a-z0-9-]*$/i.test(query) ? { query, start, end } : null
}

/** Every "/name" of a known skill, at the start or after whitespace; start is the index of the "/". */
export function findSkillMentions(text: string, names: readonly string[]): Array<{ name: string; start: number; end: number }> {
  const found: Array<{ name: string; start: number; end: number }> = []
  for (const m of text.matchAll(/(^|\s)\/([a-z0-9]+(?:-[a-z0-9]+)*)(?=$|[\s.,;:!?)])/g)) {
    if (names.includes(m[2]!)) found.push({ name: m[2]!, start: m.index! + m[1]!.length, end: m.index! + m[1]!.length + 1 + m[2]!.length })
  }
  return found
}

/** The "!tool" of a direct call at the start of the message, when that tool exists; start/end span the "!tool". */
export function findDirectToken(text: string, names: readonly string[]): { start: number; end: number } | null {
  const m = /^(\s*)!([A-Za-z_][\w.-]*)(?=\()/.exec(text)
  return m && names.includes(m[2]!) ? { start: m[1]!.length, end: m[0].length } : null
}

export function filterSkills(skills: readonly PaletteSkill[], query: string): PaletteSkill[] {
  const q = query.toLowerCase()
  // An exact name goes first, so Enter on "/brand" sends it even when "brand-voice" also exists.
  return skills.filter((s) => s.name.startsWith(q)).sort((a, b) => Number(b.name === q) - Number(a.name === q))
}

/** Prefix match on the tool name; read tools first, otherwise in the app's own order. */
export function filterTools(tools: readonly PaletteTool[], query: string): PaletteTool[] {
  const q = query.toLowerCase()
  // Read tools first, so each group header appears once and the arrow keys walk the list as it is drawn.
  const rank = (t: PaletteTool): number => (t.minMode === 'readOnly' ? 0 : 1)
  return tools.filter((t) => t.name.toLowerCase().startsWith(q)).sort((a, b) => rank(a) - rank(b))
}

export function schemaParams(schema: Record<string, unknown> | undefined): SchemaParam[] {
  const props = (schema?.properties ?? {}) as Record<string, Record<string, unknown>>
  const required = new Set(Array.isArray(schema?.required) ? (schema!.required as string[]) : [])
  return Object.entries(props).map(([name, p]) => {
    const param: SchemaParam = { name, type: typeof p.type === 'string' ? p.type : 'any', required: required.has(name) }
    if (Array.isArray(p.enum)) param.enumValues = p.enum.map(String)
    if (typeof p.description === 'string') param.description = p.description
    return param
  })
}

export type ParsedCall = { ok: true; name: string; args: Record<string, unknown> } | { ok: false; error: string }

/** `!name(...)` with an empty body or a JSON object; nothing may follow the closing parenthesis. */
export function parseDirectCall(text: string): ParsedCall {
  const state = paletteState(text.trim())
  if (state.kind !== 'signature') return { ok: false, error: 'Write the call as !tool_name({ ...json... }).' }
  const body = state.argsText.trimEnd()
  if (!body.endsWith(')')) return { ok: false, error: 'Missing the closing parenthesis.' }
  const json = body.slice(0, -1).trim()
  if (json === '') return { ok: true, name: state.name, args: {} }
  let parsed: unknown
  try {
    parsed = JSON.parse(json)
  } catch (e) {
    return { ok: false, error: `Arguments are not valid JSON: ${e instanceof Error ? e.message : String(e)}` }
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    return { ok: false, error: 'Arguments must be one JSON object.' }
  }
  return { ok: true, name: state.name, args: parsed as Record<string, unknown> }
}

function typeMatches(type: string, value: unknown): boolean {
  switch (type) {
    case 'string': return typeof value === 'string'
    case 'number': return typeof value === 'number'
    case 'integer': return typeof value === 'number' && Number.isInteger(value)
    case 'boolean': return typeof value === 'boolean'
    case 'array': return Array.isArray(value)
    case 'object': return typeof value === 'object' && value !== null && !Array.isArray(value)
    default: return true
  }
}

/** Required keys, JSON types and enum values. Keys the schema does not list are let through. */
export function validateArgs(schema: Record<string, unknown> | undefined, args: Record<string, unknown>): string[] {
  const errors: string[] = []
  for (const p of schemaParams(schema)) {
    const value = args[p.name]
    if (value === undefined) {
      if (p.required) errors.push(`${p.name} is required.`)
      continue
    }
    if (!typeMatches(p.type, value)) errors.push(`${p.name} must be a ${p.type}.`)
    else if (p.enumValues && !p.enumValues.includes(String(value))) errors.push(`${p.name} must be one of: ${p.enumValues.join(', ')}.`)
  }
  return errors
}

export interface ArgScan {
  /** keys written so far (a key counts once its closing quote and colon are typed) */
  keys: string[]
  /** where the caret is in the top-level object: in a key, in a value, or neither */
  at: 'key' | 'value' | null
  /** the key whose value the caret is in */
  key: string | null
  /** the key name being typed */
  partial: string
}

function decodeKey(raw: string): string {
  try { return JSON.parse(`"${raw}"`) as string } catch { return raw }
}

/** Reads the argument text up to the caret, tolerating the half-written JSON a user has while typing. */
export function scanArgs(text: string, caret = text.length): ArgScan {
  let depth = 0, inStr = false, esc = false, buf = '', strIsKey = false
  let pending: string | null = null
  let at: ArgScan['at'] = null
  let key: string | null = null
  const keys: string[] = []
  for (const c of text.slice(0, caret)) {
    if (inStr) {
      if (esc) { esc = false; buf += '\\' + c } else if (c === '\\') esc = true
      else if (c === '"') { inStr = false; if (strIsKey) pending = decodeKey(buf) } else buf += c
    } else if (c === '"') {
      inStr = true; buf = ''; strIsKey = depth === 1 && at === 'key'
    } else if (c === '{' || c === '[') {
      depth++
      if (depth === 1) at = 'key'
    } else if (c === '}' || c === ']') {
      depth--
      if (depth === 0) at = null
    } else if (depth === 1 && c === ':' && pending !== null) {
      keys.push(pending); key = pending; pending = null; at = 'value'
    } else if (depth === 1 && c === ',') {
      at = 'key'; key = null; pending = null
    }
  }
  return { keys, at, key, partial: inStr && strIsKey ? buf : (pending ?? '') }
}

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, i) => i)
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0]!
    row[0] = i
    for (let j = 1; j <= b.length; j++) {
      const tmp = row[j]!
      row[j] = Math.min(row[j]! + 1, row[j - 1]! + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1))
      prev = tmp
    }
  }
  return row[b.length]!
}

/** The closest of the names, when one is near enough to be a typo. */
export function closestName(names: readonly string[], name: string): string | null {
  let best: string | null = null
  let bestDistance = 3
  for (const n of names) {
    const d = distance(name.toLowerCase(), n.toLowerCase())
    if (d < bestDistance) {
      best = n
      bestDistance = d
    }
  }
  return best
}

export function suggestTool(tools: readonly PaletteTool[], name: string): string | null {
  return closestName(tools.map((t) => t.name), name)
}

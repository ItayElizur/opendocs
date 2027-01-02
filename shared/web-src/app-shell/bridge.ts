import type { AgentImage, ToolExecution } from '@officeai/agent-core'
import { randomId } from '@officeai/agent-core'
import type { MemoryInfo } from './memory'
import type { Skill } from './skills'

// WebView2 <-> .NET WebMessage bridge (chrome.webview.postMessage <->
// CoreWebView2.PostWebMessageAsJson). This is the ONLY file in the app-shell
// package that touches `chrome` directly - every message kind is wrapped in a
// named export here, so no caller elsewhere constructs a message shape by hand.
declare const chrome: {
  webview: {
    postMessage(message: unknown): void
    postMessageWithAdditionalObjects(message: unknown, objects: unknown[]): void
    addEventListener(type: 'message', listener: (ev: { data: unknown }) => void): void
  }
}

export interface ToolCallMessage {
  kind: 'tool-call'
  requestId: string
  toolName: string
  input: Record<string, unknown>
}

export interface ToolResultMessage {
  kind: 'tool-result'
  requestId: string
  output: string
  isError?: boolean
  mutated?: boolean
  summary: string
  /** pictures for the model (ToolResult.ImageBase64); null when the tool returned none */
  images?: AgentImage[] | null
}

export interface OtherMessage {
  kind: string
  [key: string]: unknown
}

/** Word's original shape - kept as a distinct type since Word's own code (entry.ts) still names it directly. */
export interface SelectionState {
  hasSelection: boolean
  preview: string
  fullText: string
}

/** The raw 'selection-changed' WebMessage, before any app-specific interpretation
 * (see `bridge.ts.md`); only bootstrap.ts's per-app logic interprets these fields. */
export interface RawSelectionPayload {
  hasSelection: boolean
  // Word
  preview?: string
  fullText?: string
  // Word: 0-based paragraph range the selection spans, so the model can
  // address it with replace_blocks.
  startBlockIndex?: number
  endBlockIndex?: number
  // Word: nothing is selected and the text cursor is in the body text (the tools resolve its paragraph when they run).
  caretInBody?: boolean
  // Word: "3 bullet L1, 4 number L2" for the list paragraphs in a small selection.
  listItems?: string | null
  // Word: set when the selection is a table/chart/SmartArt object rather than
  // plain text - the 0-based index read_object (kind table/chart/smartart) would
  // use to address it.
  objectKind?: 'table' | 'chart' | 'smartart' | null
  objectIndex?: number
  // Excel ('app: "excel"'), PowerPoint ('app: "powerpoint"'), Outlook ('app: "outlook"')
  app?: 'excel' | 'powerpoint' | 'outlook'
  // Excel (Task 2)
  sheet?: string
  address?: string
  cellCount?: number
  rows?: number
  cols?: number
  firstRow?: number
  firstCol?: string
  entireColumns?: boolean
  entireRows?: boolean
  multi?: boolean
  areaCount?: number
  effectiveAddress?: string | null
  effectiveCellCount?: number
  effectiveRows?: number
  effectiveCols?: number
  // Excel selKind 'objects' (#126): a chart, picture or shape is selected instead of cells; `sheet` is the sheet it is on.
  objects?: { name: string; type: string }[]
  // PowerPoint (Task 3)
  selKind?: 'slides' | 'shapes' | 'shapeText' | 'objects'
  slideIndexes?: number[]
  slideIndex?: number
  shapeIndexes?: number[]
  names?: string[]
  textPreview?: string[]
  shapeIndex?: number
  text?: string
  // PowerPoint: the selected slide's current layout name, so the model can
  // address edit_master_element/etc. without a separate read_slide call
  // (see `bridge.ts.md`).
  layoutName?: string | null
  // PowerPoint shapeText: level/bullet/direction of the selected paragraphs, indexed within the shape (null for a very long selection).
  paragraphs?: string | null
  // Outlook ('app: "outlook"') - the Explorer's currently-selected mail
  // item(s) / conversation. subject is the first item's subject.
  count?: number
  entryIds?: string[]
  subject?: string
  senderName?: string
  folderName?: string
  conversationTopic?: string | null
  // Outlook item window (OutlookAiAddIn/ItemPaneHost.cs): the one mail draft or appointment the pane belongs to.
  // entryId is '' until the item's first save.
  // 'calendarEvent' / 'calendarView': the main window's calendar view (TaskPaneHost.cs): the selected appointment, else the dates on screen.
  itemKind?: 'mail' | 'appointment' | 'calendarEvent' | 'calendarView'
  viewMode?: string
  firstDate?: string
  lastDate?: string
  selectedDate?: string
  calendars?: string[]
  entryId?: string
  to?: string
  cc?: string
  bcc?: string
  location?: string
  start?: string
  end?: string
  allDay?: boolean
  isMeeting?: boolean
  isOrganizer?: boolean
  requiredAttendees?: string
  optionalAttendees?: string
  resources?: string
  bodyPreview?: string
}

export interface BridgeHandlers {
  onHistoryLoaded(messages: Array<{ role: 'user' | 'assistant'; text: string }>): void
  /**
   * Selection-change notifications, sent by all three apps' C# side (Word:
   * WordAiAddIn/TaskPaneHost.cs; Excel/PowerPoint: FT-2 Tasks 2/3). Wiring
   * this unconditionally costs nothing where an app's payload shape is inert
   * to another app's handler - each app's bootstrap.ts config only reads the
   * fields relevant to it.
   */
  onSelectionChanged(selection: RawSelectionPayload): void
  /** FT-1 Task 7/8: the per-document system message, sent once in response to postLoadDocSettings(). */
  onDocSettingsLoaded(systemMessage: string): void
  /**
   * Office's own theme, read once from the registry when the pane boots and
   * sent once in response to requestOfficeTheme() - never re-sent later (by
   * design, see OfficeAi.Shared/OfficeTheme.cs), so this fires exactly once
   * per pane lifetime.
   */
  onOfficeThemeLoaded(theme: 'light' | 'dark'): void
  /** Sent once in answer to requestPaneChrome(): true when the host shows the pane without Office's own frame (Word prototype). */
  onPaneChrome?(frameless: boolean): void
  /** Office's own UI display language, read once when the pane boots and sent once
   * in response to requestOfficeLanguage() (see `bridge.ts.md`); only "he"/"en" are
   * supported, any other Office UI language resolves to "en" server-side. */
  onOfficeLanguageLoaded(language: 'en' | 'he'): void
  /** Extra system-prompt text from the host (Outlook: the mailbox's work week), sent once in response to
   * requestPromptContext(), when its lookup finishes; '' when the app has none. */
  onPromptContextLoaded(text: string): void
  /** The host found changed skills after a New chat and is reloading the page (true), or the reload failed (false). */
  onSkillsReloading?(active: boolean): void
}

const pendingToolCalls = new Map<string, (result: ToolExecution) => void>()
const pendingSkillReplies = new Map<string, (reply: SkillReply<unknown>) => void>()

// ---- Marketplace skills (PaneHostBase's skill-* messages, OfficeAi.Shared/SkillPackage.cs) ----

export type OfficeApp = 'Word' | 'Excel' | 'PowerPoint' | 'Outlook'
/** A refusal carries the host's code (e.g. "exists", "sha_mismatch") for the page's logic, and an English message. */
export type SkillReply<T> = { ok: true; data: T } | { ok: false; code: string; error: string }
export interface InstalledSkill {
  name: string
  app: OfficeApp
  /** marketplace: installed from the pane; own: a folder the user made; it: installed by IT for everyone */
  source: 'marketplace' | 'own' | 'it'
  id: string | null
  server: string | null
  /** An own skill the user published from the pane: its id on the server. */
  publishedId: string | null
}

function skillRequest<T>(kind: string, payload: Record<string, unknown>): Promise<SkillReply<T>> {
  const requestId = randomId()
  return new Promise((resolve) => {
    pendingSkillReplies.set(requestId, resolve as (reply: SkillReply<unknown>) => void)
    chrome.webview.postMessage({ kind, requestId, ...payload })
  })
}

/** Installs a downloaded skill into each app's user folder (all or none). `replace` overwrites a different skill of that name. */
export function installSkill(skill: { id: string; name: string; server: string; sha256: string; zipBase64: string; apps: OfficeApp[]; replace?: boolean }): Promise<SkillReply<{ apps: OfficeApp[] }>> {
  return skillRequest('skill-install', skill)
}

/** Removes a skill the pane installed; the user's own skills are refused ("not_marketplace"). */
export function uninstallSkill(name: string, apps: OfficeApp[]): Promise<SkillReply<{ apps: OfficeApp[] }>> {
  return skillRequest('skill-uninstall', { name, apps })
}

/** Sends one of the user's own skill folders to the Recycle Bin; a marketplace skill is refused ("not_own"). */
export function removeSkill(name: string, apps: OfficeApp[]): Promise<SkillReply<{ apps: OfficeApp[] }>> {
  return skillRequest('skill-remove', { name, apps })
}

/** Puts back the newest kept version of one of the user's own skills (the current files are kept as a version first). */
export function restoreSkill(name: string): Promise<SkillReply<{ name: string; undone: boolean }>> {
  return skillRequest('skill-restore', { name })
}

/** One of this app's skills read from its folder (the user's own, a marketplace install, or IT's): instructions and file list. */
export function readLocalSkill(name: string): Promise<SkillReply<{ name: string; description: string; argumentHint: string; body: string; files: Array<{ path: string; size: number }> }>> {
  return skillRequest('skill-local-detail', { name })
}

/** Opens one of this app's skill folders in Explorer (the user's own, or IT's). */
export function openSkillFolder(name: string): Promise<SkillReply<{ name: string }>> {
  return skillRequest('skill-open-folder', { name })
}

/** Every New chat: the host re-reads the skill folders and, only if they changed, rebuilds the page's startup script
 * and reloads the page, which opens on the new (empty) chat. Sent after the new-chat divider, which the host handles first. */
export function reloadWithNewSkills(): void {
  chrome.webview.postMessage({ kind: 'reload-with-new-skills' })
}

/** The user's own skill packed for upload (SkillPackage.PackFolder / CheckUploadZip). */
export interface PackedSkill {
  name: string
  description: string
  files: Array<{ path: string; size: number }>
  zipBase64: string
  /** Already published from this folder, under this id. */
  publishedId: string | null
}

/** The Windows folder dialog, starting in this app's skills folder; data is null when the user cancels. */
export function pickSkillFolder(): Promise<SkillReply<PackedSkill | null>> {
  return skillRequest('skill-pick-folder', {})
}

/** Packs a folder dropped on the pane. WebView2 hands the host the folder's path with the File; the page never names it. */
export function packDroppedFolder(file: File): Promise<SkillReply<PackedSkill>> {
  const requestId = randomId()
  return new Promise((resolve) => {
    pendingSkillReplies.set(requestId, resolve as (reply: SkillReply<unknown>) => void)
    chrome.webview.postMessageWithAdditionalObjects({ kind: 'skill-pack-dropped', requestId }, [file])
  })
}

/** A skill's .pdf as base64, for the page's PDF reader. The host checks the skill and path like read_skill_file does. */
export function readSkillPdf(skill: string, path: string): Promise<SkillReply<{ base64: string }>> {
  return skillRequest('skill-file-pdf', { skill, path })
}

/** The signed-in user's display name from the directory (Active Directory), or null. */
export function whoAmI(): Promise<SkillReply<{ name: string | null }>> {
  return skillRequest('skill-whoami', {})
}

/** Packs the user's own skill `name` from this app's skills folder (the Installed tab's Upload). */
export function packSkill(name: string): Promise<SkillReply<PackedSkill>> {
  return skillRequest('skill-pack', { name })
}

/** Checks and re-packs a .zip the user chose. */
export function checkSkillZip(zipBase64: string): Promise<SkillReply<PackedSkill>> {
  return skillRequest('skill-check-zip', { zipBase64 })
}

/** After publishing a folder picked or packed above: marks it as published, so Browse shows it as Yours. */
export function markSkillPublished(name: string, id: string, server: string): Promise<SkillReply<{ name: string }>> {
  return skillRequest('skill-mark-published', { name, id, server })
}

/** Every skill in the four apps' user folders, plus this app's IT-installed ones. */
export function listInstalledSkills(): Promise<SkillReply<{ items: InstalledSkill[] }>> {
  return skillRequest('skills-installed', {})
}

export function initBridge(handlers: BridgeHandlers): void {
  window.addEventListener('blur', notifyPaneBlur)
  // A click in the page. Excel's host presses Enter in a cell that is being edited (TaskPaneHost.SheetFocus.cs.md).
  window.addEventListener('pointerdown', () => chrome.webview.postMessage({ kind: 'pane-click' }), true)
  chrome.webview.addEventListener('message', (ev) => {
    const data = ev.data as OtherMessage & ToolResultMessage
    if (!data) return
    if (data.kind === 'tool-result') {
      const resolve = pendingToolCalls.get(data.requestId)
      if (!resolve) return
      pendingToolCalls.delete(data.requestId)
      resolve({
        output: data.output,
        isError: data.isError,
        mutated: data.mutated,
        summary: data.summary,
        ...(data.images?.length ? { images: data.images } : {}),
      })
      return
    }
    if (data.kind === 'skill-reply') {
      const resolve = pendingSkillReplies.get(data.requestId)
      if (!resolve) return
      pendingSkillReplies.delete(data.requestId)
      resolve(data.ok === true ? { ok: true, data: data.data } : { ok: false, code: String(data.code ?? 'failed'), error: String(data.error ?? '') })
      return
    }
    if (data.kind === 'history-loaded') {
      const messages = data.messages as Array<{ role: 'user' | 'assistant'; text: string }>
      if (messages.length > 0) handlers.onHistoryLoaded(messages)
      return
    }
    if (data.kind === 'selection-changed') {
      handlers.onSelectionChanged(data as unknown as RawSelectionPayload)
      return
    }
    if (data.kind === 'doc-settings-loaded') {
      handlers.onDocSettingsLoaded((data as unknown as { systemMessage: string }).systemMessage ?? '')
      return
    }
    if (data.kind === 'office-theme') {
      const theme = (data as unknown as { theme: string }).theme
      handlers.onOfficeThemeLoaded(theme === 'dark' ? 'dark' : 'light')
    }
    if (data.kind === 'pane-chrome') {
      handlers.onPaneChrome?.((data as unknown as { frameless: boolean }).frameless === true)
      return
    }
    if (data.kind === 'office-language') {
      const language = (data as unknown as { language: string }).language
      handlers.onOfficeLanguageLoaded(language === 'he' ? 'he' : 'en')
    }
    if (data.kind === 'prompt-context') {
      const text = (data as unknown as { text: unknown }).text
      handlers.onPromptContextLoaded(typeof text === 'string' ? text : '')
    }
    if (data.kind === 'skills-reloading') {
      handlers.onSkillsReloading?.((data as unknown as { active: unknown }).active === true)
    }
  })
}

export function requestHistory(): void {
  chrome.webview.postMessage({ kind: 'load-history' })
}

export function requestDocSettings(): void {
  chrome.webview.postMessage({ kind: 'load-doc-settings' })
}

export function requestOfficeTheme(): void {
  chrome.webview.postMessage({ kind: 'load-theme' })
}

export function requestPaneChrome(): void {
  chrome.webview.postMessage({ kind: 'load-pane-chrome' })
}

export function requestClosePane(): void {
  chrome.webview.postMessage({ kind: 'close-pane' })
}

export function requestOfficeLanguage(): void {
  chrome.webview.postMessage({ kind: 'load-language' })
}

export function requestPromptContext(): void {
  chrome.webview.postMessage({ kind: 'load-prompt-context' })
}

export function saveDocSettings(systemMessage: string): void {
  chrome.webview.postMessage({ kind: 'save-doc-settings', systemMessage })
}

// Provider API keys (provider id -> key). The host stores them DPAPI-encrypted (OfficeAi.Shared/SecretStore.cs) and
// injects them back as window.__opendocsSecrets before the page's scripts run.
export function saveSecrets(secrets: Record<string, string>): void {
  if (typeof chrome === 'undefined') return
  chrome.webview.postMessage({ kind: 'save-secrets', secrets })
}

export function injectedSecrets(): Record<string, string> {
  const injected = (globalThis as { __opendocsSecrets?: unknown }).__opendocsSecrets
  return injected && typeof injected === 'object' ? (injected as Record<string, string>) : {}
}

// Editing modes switched off by the administrator's policy.json, injected by the host (OfficeAi.Shared/ModePolicy.cs).
export function injectedDisabledModes(): string[] {
  const injected = (globalThis as { __opendocsDisabledModes?: unknown }).__opendocsDisabledModes
  return Array.isArray(injected) ? injected.filter((m): m is string => typeof m === 'string') : []
}

// Tool (or "*") -> modes in which the administrator's policy.json requires an Approve, injected by the host.
export function injectedApprovals(): Record<string, string[]> {
  const injected = (globalThis as { __opendocsApprovals?: unknown }).__opendocsApprovals
  return injected && typeof injected === 'object' && !Array.isArray(injected) ? (injected as Record<string, string[]>) : {}
}

export interface SkillServer {
  /** Absolute https URL without a trailing slash; the API is under `${url}/api/v1`. */
  url: string
  allowUpload: boolean
}

export interface AiDefaults {
  /** An AiProviderId; settings.ts ignores the whole section for an id it doesn't know. */
  provider: string
  baseUrl?: string
  model?: string
  apiKey?: string
  viewImages?: boolean
  /** The user cannot change the connection, only the model. */
  locked: boolean
  /** With locked: the models the user may pick; empty means whatever the server lists. */
  models: string[]
}

// The AI connection a new user starts with, from policy.json (ModePolicy.AiDefaultsJson), or null.
export function injectedAiDefaults(): AiDefaults | null {
  const d = (globalThis as { __opendocsAiDefaults?: unknown }).__opendocsAiDefaults as Record<string, unknown> | null | undefined
  if (!d || typeof d.provider !== 'string') return null
  const text = (v: unknown): string | undefined => (typeof v === 'string' && v.trim() ? v.trim() : undefined)
  return {
    provider: d.provider,
    baseUrl: text(d.baseUrl),
    model: text(d.model),
    apiKey: text(d.apiKey),
    viewImages: typeof d.viewImages === 'boolean' ? d.viewImages : undefined,
    locked: d.locked === true,
    models: Array.isArray(d.models) ? d.models.filter((m): m is string => typeof m === 'string') : [],
  }
}

// The organization's skill marketplace from policy.json (ModePolicy.SkillServerJson), or null: no Marketplace screen.
export function injectedSkillServer(): SkillServer | null {
  const s = (globalThis as { __opendocsSkillServer?: unknown }).__opendocsSkillServer as Record<string, unknown> | null | undefined
  return s && typeof s.url === 'string' && s.url.trim() !== '' && typeof s.allowUpload === 'boolean' ? { url: s.url, allowUpload: s.allowUpload } : null
}

// Long-term memory (OfficeAi.Shared/MemoryStore.PageJson), injected by the host; missing or malformed means off.
export function injectedMemory(): MemoryInfo {
  const m = (globalThis as { __opendocsMemory?: unknown }).__opendocsMemory as Record<string, unknown> | null | undefined
  if (!m || m.enabled !== true || !Array.isArray(m.topics)) return { enabled: false, topics: [] }
  return { enabled: true, topics: m.topics.filter((t): t is string => typeof t === 'string') }
}

/** The settings screen's "Open memory folder": the host creates the folder if needed and opens it in Explorer. */
export function openMemoryFolder(): void {
  chrome.webview.postMessage({ kind: 'memory-open-folder' })
}

// The Office app this pane runs in (ModePolicy.AppOf), injected by the host; null on an unexpected value.
export function injectedApp(): OfficeApp | null {
  const a = (globalThis as { __opendocsApp?: unknown }).__opendocsApp
  return a === 'Word' || a === 'Excel' || a === 'PowerPoint' || a === 'Outlook' ? a : null
}

// This app's skills (OfficeAi.Shared/SkillCatalog.cs), injected by the host; entries of the wrong shape are dropped.
export function injectedSkills(): Skill[] {
  const injected = (globalThis as { __opendocsSkills?: unknown }).__opendocsSkills
  if (!Array.isArray(injected)) return []
  return injected.filter((x): x is Skill => {
    const s = (x ?? {}) as Record<string, unknown>
    return ['name', 'description', 'argumentHint', 'dir', 'body'].every((k) => typeof s[k] === 'string') &&
      Array.isArray(s.files) && typeof s.modelInvocable === 'boolean' && typeof s.userInvocable === 'boolean'
  })
}

// The page lost keyboard focus. The host works out whether the user left the app (alt-tab) and, when they come
// back, puts the cursor back in the chat box instead of leaving it in the document.
export function notifyPaneBlur(): void {
  if (typeof chrome === 'undefined') return
  const active = document.activeElement
  if (active && active !== document.body) chrome.webview.postMessage({ kind: 'pane-blur' })
}

export function persistMessage(role: 'user' | 'assistant', text: string): void {
  chrome.webview.postMessage({ kind: 'append-message', role, text })
}

export function callDotNetTool(toolName: string, input: Record<string, unknown>): Promise<ToolExecution> {
  const requestId = randomId()
  return new Promise((resolve) => {
    pendingToolCalls.set(requestId, resolve)
    const msg: ToolCallMessage = { kind: 'tool-call', requestId, toolName, input }
    chrome.webview.postMessage(msg)
  })
}

export function postNewChatDivider(): void {
  chrome.webview.postMessage({ kind: 'new-chat-divider' })
}

export function postMode(mode: string): void {
  chrome.webview.postMessage({ kind: 'set-mode', mode })
}

export function postTlsBypass(enabled: boolean): void {
  chrome.webview.postMessage({ kind: 'set-tls-bypass', enabled })
}

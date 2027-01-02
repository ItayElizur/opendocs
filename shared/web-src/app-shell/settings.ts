import type { AgentStreamHandle, AgentTransport } from '@officeai/agent-core'
import { injectedAiDefaults, injectedSecrets, saveSecrets } from './bridge'
import {
  AI_PROVIDERS,
  defaultAiSettings,
  resolveAiSettings,
  streamForProvider,
  type AiProviderConfig,
  type AiSettings,
  type ReasoningEffort,
} from '@officeai/ai-provider'

// Connection settings are user-editable via the panel's Settings view
// (onSettingsSave, see bootstrap.ts) and persisted in this WebView2 profile's
// own localStorage - each app has its own separate WebView2 user-data folder
// (see WebViewBridgeHost's userDataFolder), so one shared key here never
// collides with or shares storage across Word/Excel/PowerPoint.
const SETTINGS_STORAGE_KEY = 'airchat-settings'

export interface PanelSettings {
  ai: AiSettings
  skipTlsVerify: boolean
  /**
   * 'light'/'dark' are explicit overrides; 'default' follows Office's own
   * theme, read once at pane startup (see OfficeAi.Shared/OfficeTheme.cs) -
   * not re-checked while the pane stays open. Save-gated: only written here
   * by bootstrap.ts's onSettingsSave handler, never live on click.
   */
  theme: 'light' | 'dark' | 'default'
  /** 'en'/'he' are explicit overrides; 'default' follows Office's own UI display
   * language, read once at pane startup. Same save-gating as theme (see `settings.ts.md`). */
  lang: 'en' | 'he' | 'default'
  /** Global, not per-provider - see chat-ui.ts's reasoning effort setting. 'default' omits the param entirely (today's behavior). */
  reasoningEffort: ReasoningEffort
  /** Opt-in "!" direct tool-call palette in the message box; see chat-ui.ts's Developer tools section. */
  developerTools: boolean
}

// PP-0's flat { baseUrl, apiKey, model, skipTlsVerify } shape, kept only as
// the type loadSettings() migrates FROM - never written again.
interface LegacyStoredSettings {
  baseUrl?: string
  apiKey?: string
  model?: string
  skipTlsVerify?: boolean
}

// What a user starts with until they save Settings: the administrator's policy.json aiDefaults when it has them
// (issue #151), otherwise the custom provider slot with this repo's own test/mock-server values (see `settings.ts.md`).
function startingSettings(): AiSettings {
  const defaults = defaultAiSettings()
  const policy = injectedAiDefaults()
  const id = AI_PROVIDERS.find((p) => p.id === policy?.provider)?.id
  if (!policy || !id) {
    defaults.providers.custom = { baseUrl: 'http://127.0.0.1:9000/v1', apiKey: 'test', model: 'test-model' }
    return defaults
  }
  defaults.provider = id
  const slot = defaults.providers[id]
  if (policy.baseUrl) slot.baseUrl = policy.baseUrl
  if (policy.model) slot.model = policy.model
  if (policy.apiKey) slot.apiKey = policy.apiKey
  if (policy.viewImages !== undefined) slot.viewImages = policy.viewImages
  return defaults
}

/** The administrator's locked connection (policy.json aiDefaults with "locked": true), or null. */
export function managedConnection(): { models: string[] } | null {
  const policy = injectedAiDefaults()
  return policy?.locked ? { models: policy.models } : null
}

// With a locked connection, provider, url, key and TLS checking come from the policy whatever was saved or is being
// saved; the user's only choice is the model, among the policy's list when it has one (see `settings.ts.md`).
function enforceManaged(settings: PanelSettings): PanelSettings {
  const policy = injectedAiDefaults()
  const id = AI_PROVIDERS.find((p) => p.id === policy?.provider)?.id
  if (!policy?.locked || !id) return settings
  const chosen = settings.ai.providers[id]?.model
  const allowed = chosen && (!policy.models.length || policy.models.includes(chosen))
  // A default model that is no longer in the list is not used.
  const startsOn = !policy.models.length || (policy.model && policy.models.includes(policy.model)) ? policy.model : undefined
  const slot = { apiKey: policy.apiKey ?? '', baseUrl: policy.baseUrl, model: allowed ? chosen : (startsOn ?? policy.models[0] ?? ''), viewImages: policy.viewImages }
  return { ...settings, skipTlsVerify: false, ai: { provider: id, providers: { ...settings.ai.providers, [id]: slot } } }
}

const VALID_THEMES = ['light', 'dark', 'default'] as const
const VALID_LANGS = ['en', 'he', 'default'] as const
const VALID_REASONING_EFFORTS = ['default', 'off', 'low', 'medium', 'high', 'xhigh'] as const

function normalizeTheme(value: unknown): PanelSettings['theme'] {
  return (VALID_THEMES as readonly unknown[]).includes(value) ? (value as PanelSettings['theme']) : 'default'
}

function normalizeLang(value: unknown): PanelSettings['lang'] {
  return (VALID_LANGS as readonly unknown[]).includes(value) ? (value as PanelSettings['lang']) : 'default'
}

function normalizeReasoningEffort(value: unknown): ReasoningEffort {
  return (VALID_REASONING_EFFORTS as readonly unknown[]).includes(value) ? (value as ReasoningEffort) : 'default'
}

function loadSettings(): PanelSettings {
  const defaults = startingSettings()
  try {
    const raw = localStorage.getItem(SETTINGS_STORAGE_KEY)
    if (!raw) return { ai: defaults, skipTlsVerify: false, theme: 'default', lang: 'default', reasoningEffort: 'default', developerTools: false }
    const parsed = JSON.parse(raw) as Partial<PanelSettings> & LegacyStoredSettings
    const loaded: PanelSettings = {
      // resolveAiSettings migrates the legacy flat {baseUrl, apiKey, model}
      // shape into the `custom` provider slot, so an existing user's
      // configuration survives this change instead of silently resetting.
      ai: resolveAiSettings(parsed.ai ?? parsed, defaults),
      skipTlsVerify: !!parsed.skipTlsVerify,
      theme: normalizeTheme(parsed.theme),
      lang: normalizeLang(parsed.lang),
      reasoningEffort: normalizeReasoningEffort(parsed.reasoningEffort),
      developerTools: parsed.developerTools === true,
    }
    // API keys come from the host's encrypted store. A key still sitting in localStorage (saved by an older build)
    // is moved there: persistSettings below writes it to the store and blanks it in localStorage.
    const secrets = injectedSecrets()
    let hasPlainKey = false
    for (const id of Object.keys(loaded.ai.providers) as (keyof typeof loaded.ai.providers)[]) {
      const stored = secrets[id]
      if (typeof stored === 'string') loaded.ai.providers[id].apiKey = stored
      else if (loaded.ai.providers[id].apiKey) hasPlainKey = true
    }
    if (hasPlainKey) persistSettings(loaded)
    return loaded
  } catch {
    return { ai: defaults, skipTlsVerify: false, theme: 'default', lang: 'default', reasoningEffort: 'default', developerTools: false }
  }
}

// The API keys are sent to the host (encrypted on disk) and blanked in the copy that goes to localStorage.
function persistSettings(settings: PanelSettings): void {
  const toStore = JSON.parse(JSON.stringify(settings)) as PanelSettings
  const keys: Record<string, string> = {}
  for (const [id, slot] of Object.entries(toStore.ai.providers)) {
    if (slot.apiKey) keys[id] = slot.apiKey
    slot.apiKey = ''
  }
  const managed = !!managedConnection()
  if (managed) toStore.ai.providers[toStore.ai.provider].baseUrl = ''
  localStorage.setItem(SETTINGS_STORAGE_KEY, JSON.stringify(toStore))
  // The policy's key is never copied to the user's store, and the user's own stored keys are left as they are.
  if (!managed) saveSecrets(keys)
}

let currentSettings: PanelSettings = enforceManaged(loadSettings())

// Per-turn output budget (see `settings.ts.md` for why 8192 and not smaller/configurable).
export const MAX_TOKENS = 8192

/**
 * Current connection settings, read through a function rather than a mutable
 * exported binding - every caller (in particular makeTransport()'s
 * request-time read, and bootstrap.ts's initialSettings/onSettingsSave) always
 * sees the latest saved value, never a snapshot captured at import time.
 */
export function getSettings(): PanelSettings {
  return currentSettings
}

export function setSettings(settings: PanelSettings): void {
  currentSettings = enforceManaged(settings)
  persistSettings(currentSettings)
}

export function makeTransport(): AgentTransport {
  return {
    stream(request, callbacks): AgentStreamHandle {
      const controller = new AbortController()
      // Read at request time (not at module load) so a Save takes effect on
      // the very next message without rebuilding the loop.
      const id = currentSettings.ai.provider
      const slot = currentSettings.ai.providers[id]
      const config: AiProviderConfig = {
        apiKey: slot.apiKey,
        model: slot.model,
        baseUrl: slot.baseUrl,
        reasoningEffort: currentSettings.reasoningEffort,
        viewImages: slot.viewImages,
      }
      streamForProvider(id, config, request.system, request.messages, request.tools, MAX_TOKENS, {
        onDelta: callbacks.onDelta,
        onToolCall: callbacks.onToolCall,
        onStopReason: callbacks.onStopReason,
        signal: controller.signal,
      })
        .then(() => callbacks.onDone())
        .catch((e: unknown) => {
          const message = e instanceof Error ? e.message : String(e)
          // A server may echo the key in its error; the managed one is not for the user to see.
          callbacks.onError(managedConnection() && slot.apiKey ? message.split(slot.apiKey).join('***') : message)
        })
      return { cancel: () => controller.abort() }
    },
  }
}

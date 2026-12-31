import type { AiProviderConfig, AiProviderId, AiProviderMeta, AiSettings, LegacyAiSettings } from './types'

export const AI_PROVIDERS: AiProviderMeta[] = [
  {
    id: 'anthropic',
    label: 'Claude',
    keyPlaceholder: 'sk-ant-api03-...',
    viewsImages: true,
  },
  {
    id: 'gemini',
    label: 'Gemini',
    keyPlaceholder: 'AIza...',
    viewsImages: true,
  },
  {
    id: 'deepseek',
    label: 'DeepSeek',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'openai',
    label: 'OpenAI',
    keyPlaceholder: 'sk-...',
    viewsImages: true,
  },
  {
    id: 'custom',
    label: 'Custom',
    keyPlaceholder: 'API Key',
    needsBaseUrl: true,
  },
]

/** Whether tools may show this model pictures: the user's own setting, else the provider's default. */
export function canViewImages(provider: AiProviderId, config: Pick<AiProviderConfig, 'viewImages'> | undefined): boolean {
  return config?.viewImages ?? AI_PROVIDERS.find((p) => p.id === provider)?.viewsImages === true
}

/**
 * Fresh settings with no model chosen and an empty key,
 * except providers listed in `defaultApiKeys` (e.g. an app-specific
 * preconfigured Anthropic key). Callers own that policy; this package
 * has no hardcoded keys.
 */
export function defaultAiSettings(
  defaultApiKeys?: Partial<Record<AiProviderId, string>>,
): AiSettings {
  const providers = {} as AiSettings['providers']
  for (const meta of AI_PROVIDERS) {
    providers[meta.id] = {
      apiKey: defaultApiKeys?.[meta.id] ?? '',
      model: '', // no built-in model: the user picks one from the provider's own list (issue #212)
      baseUrl: meta.needsBaseUrl ? '' : undefined,
    }
  }
  return { provider: 'custom', providers }
}

/**
 * Merge on-disk settings over freshly computed defaults, migrating the
 * pre-provider shape (a single OpenAI-compatible endpoint) into the
 * "custom" provider slot. `stored` is whatever the caller read from its
 * settings file (already JSON-parsed); this function does no file I/O.
 */
export function resolveAiSettings(
  stored: Partial<AiSettings> & LegacyAiSettings,
  defaults: AiSettings,
): AiSettings {
  if (!stored.providers) {
    if (stored.apiKey) {
      defaults.providers.custom = {
        apiKey: stored.apiKey,
        model: stored.model ?? '',
        baseUrl: stored.baseUrl ?? 'https://api.openai.com/v1',
      }
    }
    return defaults
  }
  // Drop provider ids that no longer exist (e.g. a removed provider saved by an older build).
  const known = new Set<string>(AI_PROVIDERS.map((p) => p.id))
  const providers = { ...defaults.providers }
  for (const [id, cfg] of Object.entries(stored.providers)) {
    if (known.has(id)) providers[id as AiProviderId] = cfg
  }
  return {
    provider: stored.provider && known.has(stored.provider) ? stored.provider : defaults.provider,
    providers,
  }
}

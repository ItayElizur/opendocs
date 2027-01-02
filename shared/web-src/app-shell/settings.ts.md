# settings.ts — relocated comment history / rationale

## `PanelSettings.lang`

```
'en'/'he' are explicit overrides; 'default' follows Office's own UI
display language, read once at pane startup (see
OfficeAi.Shared/OfficeLanguage.cs) - not re-checked while the pane stays
open. Same save-gating as theme. Previously this preference was threaded
through chat-ui.ts's Save payload but never actually persisted here - a
pre-existing gap now closed alongside adding the 'default' option.
```

## `startingSettings`

What a user has before they ever save Settings.

**With `aiDefaults` in the administrator's `policy.json` (issue #151):** that provider is selected, and its slot gets
the policy's `baseUrl`, `model` and `apiKey` where given. `ModePolicy` validates the section and the host injects it as
`window.__opendocsAiDefaults`. These are starting values, not locks: once the user saves Settings, every provider slot
is stored in `localStorage`, so later policy changes don't reach them. A policy `apiKey` is also copied into the user's
own encrypted store (`secrets.bin`) on that save. A key the administrator rotates later therefore reaches only users
who never saved Settings. Others enter the new key themselves.

**Without it:** the old behaviour. OpenDocs is an air-gapped/on-prem-oriented deployment. `defaultAiSettings()`
already defaults to the `custom` provider, but with an empty base URL, key and model, so only the custom slot's
starting values are overridden (the test/mock-server endpoint). A fresh profile behaves exactly as it did before PP-6.

## `MAX_TOKENS`

```
Per-turn output budget. 1024 was too small for models that spend budget on
reasoning before emitting visible text: the provider returned
finish_reason=length with zero content and the run ended in an unexplained
empty reply (PP-4). 8192 is comfortably above a long tool-using turn's real
output while staying well under every supported provider's per-request cap
- checked against the models the built-in provider lists held when this was written (providers.ts has no model lists now, issue #212)
(Claude/GPT/Gemini/DeepSeek families all support output limits well above
8192 via their APIs). Not made user-configurable from Settings: it's a
footgun with no better default a user could pick, and Settings is already
growing in PP-6/FT-1.
```

## API keys are not in localStorage (2026)

`persistSettings` blanks every provider's `apiKey` in the copy written to `localStorage` and sends the keys to the host
(`save-secrets`). The host keeps them encrypted with the Windows user's key (DPAPI) in `<app data folder>\secrets.bin`
(`OfficeAi.Shared/SecretStore.cs`) and injects them into the page before its scripts run as `window.__opendocsSecrets`
(`WebViewBridgeHost`), which `loadSettings` reads. A key still in `localStorage` from an older build is moved over the first time
the settings load. If the secrets file is lost, the keys are simply blank and the user enters them again.

## Locked connection (#264)

`enforceManaged` runs on load and on every save, so neither a saved setting nor the settings form can change the
provider, URL, key, TLS checking or whether the model can view images (`viewImages`). The page's form is not given the URL or key; `bootstrap.ts` fills them in for the
model list and Test connection. This hides the key, it does not protect it (`policy.json` is readable by all users);
the owner accepted that while there is no gateway. See `docs/it-deployment.md`.

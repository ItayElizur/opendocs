# models.ts

Issue #212: the settings panel's model field shows the provider's own list instead of a built-in one.

Endpoints, all through the page's own `fetch` (so the host's TLS bypass applies, as for chat):
- Claude: `GET https://api.anthropic.com/v1/models?limit=1000` with `x-api-key`, `anthropic-version` and the
  `anthropic-dangerous-direct-browser-access` header that chat already sends.
- Gemini: `GET https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000` with `x-goog-api-key`; only models
  whose `supportedGenerationMethods` has `generateContent` are kept, `models/` is cut from the name, and `nextPageToken`
  is followed (at most 5 pages).
- OpenAI, DeepSeek and Custom: `GET <base>/models`; `Authorization: Bearer` only when a key is entered (a Custom server
  may need none). The answer is `{ data: [{ id }] }`; a bare `{ models: [...] }` or a list of strings is accepted too.

Filtering, best evidence first:
1. What the provider says. Gemini: `supportedGenerationMethods` must hold `generateContent`. A gateway row that carries a
   `type` or `mode` (embeddings, image, audio…), `architecture.output_modalities` (OpenRouter style) or
   `capabilities.completion_chat` (Mistral style) is judged by that and never by its name.
2. Lists that hold chat models only (Claude, DeepSeek) are not filtered.
3. Only when a row says nothing (OpenAI's list has just id, created and owned_by; most local servers the same), or for
   Gemini models that say `generateContent` but are speech or image models: the name. Names with embed, whisper, tts,
   dall-e, moderation, transcribe, speech, realtime, audio, image, codex, deep-research,
   computer-use, live or rerank are left out; for OpenAI only, also instruct, davinci and babbage (completion-only; on a
   self-hosted server "-Instruct" is how chat models are named, so it is kept there). A model hidden by mistake can still be typed ("Other (type a name)").

Caching: a `Map` per provider, address and key, in memory only. The refresh button skips it.

NOT VERIFIED against live endpoints (no keys were available when this was written): that each endpoint answers a browser
request from `http://appassets.local` (CORS), the Anthropic `limit` maximum, DeepSeek's answer shape, and that an empty key
for Custom sends no auth header. The field names read from gateway rows (`type`, `mode`, `architecture.output_modalities`, `capabilities.completion_chat`)
are from memory of those gateways' formats, not checked against them. The unit tests cover only the parsing and the filter.

# loop.ts — relocated comment history / rationale

## `finishTurn` — empty assistant text normalization

```
Models often end a tool-using run with an empty text turn ("I'm done").
Leaving assistant text empty in history then poisons the next user
prompt: Anthropic rejects empty content arrays, Gemini rejects empty
parts, and OpenAI-compatible routes send content:null with no tool_calls —
all of which make follow-up turns fail or return empty again (first prompt
works, second shows "no summary").
Same normalization as restore(), applied unconditionally: cancelled and
read-only empty turns poison follow-ups just the same. onDone still
reports the raw turn text so app UIs keep their localized fallbacks
instead of surfacing this English placeholder.
```

## `MAX_TOOL_PICTURES`

A tool result can carry pictures (`view_slide`). Every request resends the whole history, so each picture kept is paid
for again on every turn, and a self-hosted server may limit the pictures in one request. Only the newest 4 stay, counted
over the whole conversation, one turn that asked for more included. A dropped picture leaves a note in its result, so the
model asks for it again instead of describing something it no longer sees. Because the count is bounded, pictures are
not counted in the compaction budget: their base64 (100 KB to 1 MB each) would otherwise trigger a compaction that text
alone does not need. The summary request sends none of them.

## `redact` option

```
Redacts the user's own configured model API key from an outgoing user message,
so a key pasted into the chat does not reach the model API verbatim. The app
shell supplies the function (it knows the configured keys). It used to be a
regex that rewrote anything key-shaped (sk-..., URL credentials, password
assignments); that was narrowed on purpose. Tool inputs and tool results are
never redacted: a direct "!" tool call stores its arguments as typed.
```

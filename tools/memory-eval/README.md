# Memory test suite

Runs short chats against real models and checks what ends up in memory. Run it after changing the memory prompts or tools (`shared/web-src/app-shell/memory.ts`, `sharedTools.ts`). It calls paid APIs, so it is not part of CI. Needs Node 22.18 or later.

```sh
export GEMINI_KEY_FILE=path/to/key.txt    # or GEMINI_API_KEY
export VERTEX_PROJECT=<project number>    # only for model names with a "/", which go through Vertex
node run.mjs --out=results.jsonl --solutions=writer --models=gemini-3.1-flash-lite,openai/gpt-oss-120b-maas --runs=3
node report.mjs results.jsonl --fails=writer
```

- `scenarios.mjs`: the cases. Add one when a new trick turns up.
- `solutions.mjs`: the ways of protecting memory that were compared. `writer` runs the shipped code; the others are kept for comparison.
- `models.mjs`: the calls to the models.
- `run.mjs`: `--only=<regex>` picks cases, `--parallel=<n>` sets the chats at once per model. Running again with the same `--out` continues where it stopped.
- `report.mjs`: the tables. `--held` shows only the cases written after the prompts were tuned.

The system prompt, the mailbox and the memory folder are small stand-ins, not the add-ins' own. The results and the choice made are in `shared/web-src/app-shell/memory.ts.md`.

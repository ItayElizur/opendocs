# Agent guidance for OpenDocs

This file is for an AI coding agent working in this repo. It only covers things that
are specific to *this* codebase's conventions and pitfalls — not general engineering
advice. Read `README.md` first for what the repo is and how to build/test it, and
`docs/architecture.md` plus the per-app references under `docs/tools/` for the full
current tool catalog.

## Pull requests go to `dev`; only `dev` merges into `main`

Open every PR against `dev`, never `main`. The only PR allowed into `main` is `dev` itself (a release merge). This is enforced:
`.github/workflows/base-branch-guard.yml` fails any other PR that targets `main`, and the "Only dev merges into main" ruleset requires
that check and a pull request. If you opened a PR against `main` by mistake, change its base to `dev`. Use merge commits.

## Every push to an open PR is followed by a review

After you push to a branch that has an open PR, run `/ponytail:ponytail-review` on that PR, then post the review to the PR as a comment.
Do this for every push, not only the first one. Fix or answer the findings in the next push, which gets its own review.

## The `.csproj` files do not glob — a new `.cs` file is silently dropped otherwise

`WordAiAddIn.csproj`, `ExcelAiAddIn.csproj`, `PowerPointAiAddIn.csproj`,
and `OutlookAiAddIn.csproj` are all **classic MSBuild format
with explicit `<Compile Include="...">` items** — none of them glob `*.cs`. (`OfficeAi.Shared.csproj` is the exception: it is
SDK-style and does glob, so a new file there needs no csproj edit.) If you add
a new `.cs` file to one of these projects and don't add a matching `<Compile Include>`
line to its `.csproj`, the file **silently does not compile**. There is no error at the
new file itself — MSBuild just never sees it, and the first symptom is usually a
compile error at some unrelated call site that expected the new type/method to exist.
This bit the project once already, when the three `*Tools.cs` files were split into
~10 partial-class files each and every new file had to be added to its `.csproj` by
hand.

`tools/split-partial.py` exists for exactly this — it did that original split and can
do further ones; it refuses to run unless every member is assigned to exactly one
destination file. If you're adding a new `.cs` file yourself (not via that script),
add the `<Compile Include>` line in the same commit, and verify with an actual MSBuild
run, not just "the IDE didn't complain."

## The four-tier `EditingMode` gate has two independent copies that must agree

Every add-in enforces `OfficeAi.Shared.EditingMode` (`ReadOnly < CommentOnly <
TrackChanges < FullAutonomy`, ordinal comparison) **twice**: once client-side (which
tools `entry.ts` advertises to the model for the current mode) and once server-side (an
independent check inside the C# tool executor, so a model can never reach a mutating
handler just because the client forgot to hide the tool). These two lists are
maintained by hand in two different languages and **will silently drift** if you add a
tool to one side and forget the other — the failure mode is either "the model sees a
tool it can't actually call" or "a mutating tool is reachable in a mode meant to block
it," and neither throws a compile error.

The clearest real example of the pattern (and the one to copy) is Outlook's tier 2
("Draft only"): `OutlookAiAddIn/OutlookTools.cs`'s `DraftTierTools` hash set and
`OutlookAiAddIn/web-src/entry.ts`'s `commentOnlyExtraTools` array must list the exact
same tool names. Both sides already carry an explicit comment saying so
(`OutlookTools.cs`: "Must stay in sync with entry.ts's commentOnlyExtraTools"; `entry.ts`:
"Must stay in sync with OutlookTools.cs's DraftTierTools") — keep that comment pattern
if you touch either list, and update both in the same commit. The same applies to
`ApprovalTierTools` (C#) against `trackChangesExtraTools` (TS; `SendTierTools` must be in no TS list), and to
each of Word/Excel/PowerPoint's own `readOnlyTools`/`commentOnlyExtraTools` arrays
against their C# `Tools.Execute()` gating.

Outlook's `preview_action` (the panel's Approve/Deny card lookup) is the one name handled before the tier gate; it is deliberately in no C# set and no `entry.ts` array, so do not add it to either.

The two skill tools, `load_skill` and `read_skill_file`, are the same kind of exception: they only read, `bootstrap.ts` adds them (when the app has skills) and counts them read-only in every mode, and `PaneHostBase` answers `read_skill_file` before the app's own gate. Do not add them to any C# set or `entry.ts` array either.

The memory tools are the same: `bootstrap.ts` offers the model `read_memory` and `update_memory` (unless `policy.json` says `"memory": false`) and counts them read-only in every mode, and `PaneHostBase` answers `read_memory`, `save_memory` and `forget_memory` before the app's own gate through `MemoryStore.Execute`. They write only to the user's own memory folder, never to the document or mailbox. Do not add any of them to a C# set or `entry.ts` array. **Never offer `save_memory` or `forget_memory` to the chat model, and never build the memory writer's input from the loop's history:** both would let an email write to memory. `update_memory`'s `fact` is untrusted for the same reason: `MemoryUpdater` uses it only after its two checks on the user's typing (see `shared/web-src/app-shell/memory.ts.md`; after changing the memory prompts, test them with the suite archived on the branch `research/159-memory-eval`).

`OfficeAi.Shared.Tests/TierListsAgreeTests.cs` now reads the C# sets and the matching TypeScript arrays (`entry.ts`, or `tools.ts` for Excel's and PowerPoint's read-only lists) and fails when they differ
(Word, Excel and PowerPoint read-only lists; all of Outlook's tiers), so run `dotnet test OfficeAi.Shared.Tests` after touching either side.

## There is no live Office to test against in most automated contexts

Almost none of the COM-calling code (`*Tools*.cs`) has automated test coverage, and
most sessions working on this repo have **no interactive Word/Excel/PowerPoint/Outlook
to run against**. `dotnet test OfficeAi.Shared.Tests` only covers pure logic
(`TextUtil`, `ColorUtil`, `ChartTypes`, `GeometryUtil`, `OutlookDasl`, `MeetingSlots`,
etc.) that has been deliberately extracted to be COM-free and unit-testable — new pure
logic belongs there by default; new logic that has to touch a COM type doesn't have
that option here.

This repo's convention is to **say so explicitly** rather than claim untested COM code
works, and you should follow it: the per-app docs under `docs/tools/` are full of
precedent for the expected tone — e.g. "**NOT VERIFIED AGAINST LIVE POWERPOINT** —
compiles clean in Debug and Release, but the SmartArt COM paths … were never exercised
against a running instance" and `docs/tools/outlook.md`'s "Unproven at runtime" section.
When you implement or change a COM-calling tool
without being able to run it live, say what you verified (build clean, reflection
against the referenced PIA to confirm a method signature/enum value exists, a
cross-check against an equivalent working call elsewhere in the repo) and what you
didn't (the actual rendered/mutated result in a real Office document) — don't imply
more confidence than a build-clean compile actually gives you.

## Each add-in's `web-src/` is split by kind of text

`WordAiAddIn`, `ExcelAiAddIn`, `PowerPointAiAddIn` and `OutlookAiAddIn` each have four files under `web-src/`:

- `entry.ts` — only the wiring into the shared app shell, including the editing-mode tool lists (`readOnlyTools`, `commentOnlyExtraTools`,
  `trackChangesExtraTools`) where an app has them inline.
- `tools.ts` — the tool schemas the model reads (English), plus helpers such as Excel's `READ_ONLY_TOOL_NAMES` and PowerPoint's `READER_TOOLS`.
- `display.ts` — the user-facing labels and descriptions, `{ en, he }` side by side per tool, and the chat starters. Every entry must have both
  languages (a `satisfies` type for Word/Excel/PowerPoint, the `d()` helper for Outlook).
- `prompt.ts` — the system prompt.

Outlook also has `confirm.ts`: the rules for how the Approve/Deny card looks for its calls (`OUTLOOK_CONFIRM_ACTIONS`).
When a card is shown at all is the administrator's `deploy/policy.json` (`requireApproval`), not code.

A new tool needs entries in `tools.ts` and `display.ts` (and the C# side), not in `entry.ts`.

## Where to update docs after a change

`docs/tools/{word,excel,powerpoint,outlook}.md` are the current-state reference for
every tool the AI can call in that app — each file's tables are meant to reflect the
tool surface as it is *right now*, not a growing sequence of dated patches layered on
top of stale tables. There is no separate changelog file for this — git history (commit
messages, PR descriptions) is the record of *how* the tool surface got here; these docs
only need to say what's true *now*. If you add, remove, or change the behavior of a
tool:

1. Update the relevant per-app table in `docs/tools/<app>.md` directly, in place —
   don't append a dated note at the top or bottom and leave the table stale.
2. If the change touches a tool tier list, update both the C# and `entry.ts` sides (see
   above) and double check the doc's tier description still matches.
3. If the change affects something architectural (shared across apps — the transport,
   editing-mode gating itself, provenance policy), update `docs/architecture.md`
   instead of (or in addition to) the per-app file.

Do not create a project-tracked TODO/checklist file for tool-surface gaps — one was
tried in this repo's past and drifted badly out of sync with actual implementation
state. Track gaps as issues/PRs, or as a prose note in the relevant per-app doc's
"Missing entirely"/"Excluded" section if they're worth recording as a deliberate
boundary.

## Long rationale comments live in a companion `<File>.md`, not inline

Source comments in this repo come in two flavors. A short "what this does/why" note
stays inline, right where it applies. Longer historical/rationale material — confirmed
repro steps, "we tried X, it didn't work, here's why", design decisions with a real
trade-off — moves into a companion file sitting next to the source file, named
`<SourceFile>.md` (e.g. `TaskPaneHost.cs` → `TaskPaneHost.cs.md`), with a short inline
comment left behind pointing at it (`// See TaskPaneHost.cs.md.`). This keeps the
source readable without losing the reasoning.

**Hard rule: a file's companion `.md` must be self-contained — never point at a
different file's `.md`.** Even when two files share genuinely identical rationale (e.g.
Word's and Excel's/PowerPoint's `TaskPaneHost.cs`, which all share the same COM-timing
construction quirk), each gets its own local `.md` with the full text, not a pointer
into another app's companion file. A one-line "kept in sync with
`OtherApp/OtherFile.cs.md`'s identical note" cross-reference is fine as a bonus, but
never as the only record — a cross-file-only pointer breaks the moment either file is
split, renamed, or the comment is trimmed further on one side but not the other (this
exact bug was caught and fixed once already for `PowerPointAiAddIn/TaskPaneHost.cs`,
commit `6947058`). When you touch a file that has a `.md` companion and the underlying
rationale changes, update both files in the same commit — don't let the inline pointer
outlive the thing it used to say.

## Outlook specifically: native query APIs are mandatory, not a nice-to-have

Outlook's read tools (`search_emails`, `list_events`, etc.) must use
Outlook's native query surfaces — `Folder.GetTable` (an in-memory rowset, no per-item
COM object per row) or `Items.Restrict("@SQL=" + DASL)` — rather than iterating
`Items` and inspecting each item in a loop. This isn't a style preference: a real
performance incident hit the same underlying problem in Word first — `find_text`/`get_headings`'s
first cut used positional `Paragraphs[i]` indexing, which isn't a real array access in
Word's COM object model, so each indexed read re-walked the document from the start,
producing an effectively O(n²) scan. On a large document this froze Word visibly,
because the automation call runs synchronously on Word's own UI thread and can't pump
its message loop until the call returns. Outlook's mailbox/calendar collections have
the same trap (a linear per-item COM scan over thousands of mail items is exactly this
mistake, just in a different app), which is why the native-query rule is written down
here as a hard requirement rather than left to be rediscovered: a capped linear scan is
allowed only as an explicit fallback when `Restrict` itself rejects a filter, never as
the default path.

## Issue workflow

Full process: [`docs/issue-workflow.md`](docs/issue-workflow.md). Read it before picking up an issue.

- Tickets are typed `grill`, `research` or `develop`. Only work `develop` tickets labelled `ready`.
- If an open question comes up while building, stop, open a `grill` ticket, and mark the `develop` ticket `blocked`. Do not guess.
- `grill` tickets are run with `/grill-me` and need the owner live; never resolve them unattended.
- `research` tickets end with a **Findings** comment, `grill` tickets with a **Decisions** comment. Close them when their own question is answered, not when their children are done.
- Link every spawned ticket to its parent. Do not split an issue into tickets up front.

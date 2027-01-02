# Architecture — OpenDocs

OpenDocs drives the **real desktop Office applications** (Word, Excel, PowerPoint,
Outlook) via VSTO + COM interop
(`Microsoft.Office.Interop.{Word,Excel,PowerPoint,Outlook}`) — there is no web renderer
or clone involved. The chat UI runs in a WebView2 page inside a CustomTaskPane; tool
calls cross a `chrome.webview.postMessage` ⇄ `CoreWebView2.PostWebMessageAsJson` JSON
bridge (`OfficeAi.Shared/ToolProtocol.cs`) into C# handlers that call the COM object
model directly — there is no Electron/IPC hop. Word/Excel/PowerPoint attach one pane per
document window (keyed by `Hwnd`); Outlook attaches one pane per `Explorer` window
(keyed by COM identity, since `Explorer` has no `Hwnd`) and nothing to Inspectors — see
[`docs/tools/outlook.md`](tools/outlook.md).

`shared/web-src/{agent-core,ai-provider}` provide the agent loop and multi-provider
transport (`anthropic`/`gemini`/`deepseek`/`openai`/`custom`), `maxTurns`
default of 30. Provider/model/key selection, the settings screen, and the transport live
once in `shared/web-src/app-shell/` (`getSettings` / `makeTransport` / `onSettingsSave`,
persisted in WebView `localStorage`, except the API keys, which the host keeps DPAPI-encrypted: see `settings.ts.md`), shared by all four add-ins including Outlook —
`makeTransport` routes via `streamForProvider` to whichever provider the user picks in
the Connection section of the settings screen (which also has a "Test connection" button), and switches model with the
button next to the editing mode in the composer. The settings screen groups everything into sections, one open at a time. `streamForProvider`
(`ai-provider/stream.ts`) streams one model turn through the Vercel AI SDK (`ai`,
`@ai-sdk/anthropic`, `@ai-sdk/google`, and `@ai-sdk/openai-compatible` for
openai/deepseek/custom, pinned in `shared/package.json`), with no SDK retries and no SDK
tool execution: `AgentLoop` still runs the tools, the turn cap, compaction and cancel.

**The model field (issue #212).** There is no built-in model list and no default model. The field is grayed out until
the provider can be asked: a key for Claude, Gemini, OpenAI and DeepSeek, the Base URL for Custom (its key is optional).
Then `listModels` (`ai-provider/models.ts`, the page's own `fetch`, so the TLS bypass applies; the form's checkbox
counts for that call) fills a dropdown. It runs when settings open, when the key or URL field is left, and on the refresh
button; never per keystroke (the dropdown opens as a popup of about 7 rows with a scrollbar, using Chromium's customizable select; a WebView2 without it shows the native popup); the answer is cached in memory per provider, address and key. The dropdown ends with
"Other (type a name)", and a saved model (or one set by `aiDefaults`) always stays selectable. If the call fails the
field is a plain text box with one grey line saying why. Chat models are told apart by what the provider reports first
(Gemini's `supportedGenerationMethods`, a gateway's type, mode, output modalities or chat capability) and by the
model's name only as a last resort; Claude's and DeepSeek's lists are not filtered. With no model chosen, a message is
answered with "Choose a model in settings first." See `models.ts.md` for the endpoints and what is not verified.
`shared/chat-ui/transport-contract.test.ts` pins what the transport reports and sends for
every provider; run it after an SDK upgrade.

### Pictures in tool results

A tool can return a picture for the model to look at; PowerPoint's `view_slide` is the only one. `ToolResult.ImageBase64`
goes over the bridge as `images`, into `ToolExecution.images` and the loop's history. `ai-provider/stream.ts` sends it inside
the tool result for Claude and Gemini, and in a user message right after the tool results for OpenAI, DeepSeek and Custom,
whose SDK provider would otherwise send the base64 as text (`stream.ts.md`). The history keeps the newest 4 pictures
(`loop.ts.md`). Pictures are never saved with the chat.

Whether the model can view images is a checkbox saved with each provider in Settings ("This model can view images"). It
starts on for Claude, Gemini and OpenAI, and off for DeepSeek and Custom; `aiDefaults.viewImages` in `policy.json` sets the starting value.
When it is off, the tools an app lists in `pictureTools` are not offered, and pictures already in the history are not sent.
Sending a slide's picture shares everything visible on the slide, photos included, with the configured AI provider, where the other
tools send only its text and formatting.

There is **no web-search/image-generation capability** anywhere in the
repo, and no media analysis beyond `view_slide`. This is a deliberate scope decision — the deployment target is air-gapped (see
the explicit rejection of remote URLs in `add_image` and in `edit_picture`'s `add`/`replace` in the per-app docs) —
not an oversight. **`get_attachment` is a partial exception:** Outlook's `get_attachment`
saves an email attachment to a local file and extracts text from text-family and
OpenXML (`.docx/.xlsx/.pptx`) types via `OfficeAi.Shared/AttachmentText/` — but never
fetches anything remote, never handles PDF or images, and cannot feed a binary to the
model. See [`docs/tools/outlook.md`](tools/outlook.md).

## Editing-mode gating

Every add-in enforces a shared `OfficeAi.Shared.EditingMode` enum (`ReadOnly |
CommentOnly | TrackChanges | FullAutonomy`), filtered client-side (which tools are
advertised to the model) *and* re-enforced server-side in each `Tools.Execute()`
(mutating tools blocked outright in Read Only / Comment Only mode, regardless of what
the model requests). Outlook repurposes all four tiers with its own meaning (Read only /
Draft only / Actions with approval / Full autonomy) rather than dropping two — see
[`docs/tools/outlook.md`](tools/outlook.md) for the mapping.

`save` (Word, Excel, PowerPoint) is defined once in `shared/web-src/app-shell/sharedTools.ts`, which exports it in
`SHARED_TOOLS` / `SHARED_TOOL_DISPLAY`; all three `entry.ts` files spread those in, so another shared tool is one more
entry there and no per-app change. It needs no tier-list entry: it is advertised from Track Changes up
because it is not read-only, and each C# gate blocks it below that. Its Save As path is a modal dialog on the
UI thread that Stop cannot cancel. The C# side is shared too: `OfficeAi.Shared/SaveTool.cs` holds the flow and result
messages, each app supplies only its two COM steps, and `saveAs` must be true or false (anything else is an error).

These two enforcement points (client-side `entry.ts` tool lists, server-side C# gate
sets) are maintained by hand in two different languages and **will silently drift** if a
tool is added to one side and not the other — see `CLAUDE.md` for the concrete example
and the rule to follow when touching either side.

### Modes switched off by the administrator

`policy.json` in the install folder (next to the per-app folders; `deploy/policy.json` is the copy the installer ships)
lists modes to switch off per app: `{ "disabledModes": { "Outlook": ["fullAutonomy"], "Word": [] } }`. The app keys are
`Word`, `Excel`, `PowerPoint` and `Outlook` (an app left out has every mode on), and the modes use the wire names
`readOnly`, `commentOnly`, `trackChanges`, `fullAutonomy` (in Outlook these are Read only / Draft only / Automate
approvals / Full autonomy). It works on whole modes, not on individual tools. `OfficeAi.Shared/ModePolicy.cs` reads it
once per Office process and picks the app's list by the add-in's folder name. A file that cannot be read or parsed, or
that names an unknown app or mode, switches every mode off in every app rather than leaving a mode open by mistake. The
host passes the app's list to the page as `window.__opendocsDisabledModes`.
`bootstrap.ts` shows those modes grayed out and unselectable in the menu and the settings scope control, and starts in
the app's default mode if that one is still on, otherwise the first one left. With no mode left, the mode button is hidden, the model is
offered no tools and the chat says the administrator turned the modes off. The server side is enforced once in
`PaneHostBase.ExecuteToolUnderPolicy`, ahead of each app's own tier gate. When any mode is disabled, it refuses every
tool call while the pane is in a disabled mode or has not reported a mode yet (`ModePolicy.Blocks`). A disabled mode
is never passed on to the app's `SetMode`. Before every call the pane stores its own mode again under its current chat
id. That id changes on a new document's first save, when the app's `ModeFor` would otherwise fall back to Full
autonomy, and Outlook's panes share one mode per mailbox. Changes to the policy take effect when Office is restarted.

## Direct tool calls (Developer tools)

An opt-in setting (`developerTools`, saved with the other panel settings, off by default) turns on a `!` palette in the shared chat UI (`shared/chat-ui/tool-palette.ts` for the rules, `chat-ui.ts` for the popup). `!name({json})` runs one tool without the model: `bootstrap.ts` sends it through `callDotNetTool` (the same bridge the model's calls use), so the server-side editing-mode gate applies unchanged and nothing here bypasses it. The client also locks tools outside the current mode, using the same `availableForMode()` sets that filter what the model is offered. The finished call is added to the loop's history (`AgentLoop.recordToolExchange`), so the next model turn sees what was run. No tool or tier list changes are involved.

## Skills

A skill is a folder in the Agent Skills format that Claude Code uses: a `SKILL.md` (frontmatter `name`,
`description`, optional `argument-hint`, `disable-model-invocation`, `user-invocable`, then markdown instructions),
plus any references, templates or images next to it. Each app has its own skills, in two folders: the machine's
`InstallRoot\skills\<App>\` (installed by IT, next to `policy.json`) and the user's
`%LOCALAPPDATA%\OpenDocs\<App>\Skills\`. A machine skill wins over a user skill of the same name.

- **Reading.** `OfficeAi.Shared/SkillCatalog.cs` reads both folders and the host hands the catalog to the page as
  `window.__opendocsSkills`, in the startup script that runs before the page's own scripts (see `SkillCatalog.cs.md`).
- **Picking up changes.** Skills change only at a New chat, never in the middle of one. Every New chat asks the host
  to compare the folders on disk with the catalog in the startup script; if they differ (the Marketplace, or a folder
  edited by hand), it rebuilds the script and reloads the page, which opens on the new, empty chat. After a Marketplace
  install or removal the chat shows a closable "start a new chat (+)" banner. See `WebViewBridgeHost.cs.md`.
- **The model.** `shared/web-src/app-shell/skills.ts` builds every piece of skill text. The system prompt lists the
  skills the model may load (`catalogPrompt`). Two tools exist only when the app has at least one skill:
  `load_skill {name}`, answered by the page from the catalog, and `read_skill_file {skill, path}`, answered by
  `PaneHostBase.ExecuteToolUnderPolicy` after the policy check. `read_skill_file` reads only files from the skill's
  scanned list, never through a link. Both only read, so `bootstrap.ts` counts them read-only in every mode and
  neither is in any app's C# tier set or `entry.ts` list (like `preview_action`; `TierListsAgreeTests` is unaffected).
- **Office files in a skill.** `.docx`, `.xlsx`, `.pptx`, `.thmx` and `.pdf` files in a skill are listed under their own heading in the
  skill text. `read_skill_file` returns a bounded, read-only description of one (`SkillOfficeFile.cs`: 20 MB file limit,
  zip-bomb guard, 12,000 characters of output; no comments, tracked deletions, hidden content, notes or document properties;
  nothing is run or followed) headed by a line saying it is example material, not instructions. Those extracts go to the
  configured AI provider like any other document context; the file itself is never uploaded. The shared tool
  `insert_skill_template` (Word, Excel, PowerPoint; Track Changes and up, like any edit) adds the matching template to the
  OPEN document, with the same path checks as `read_skill_file` (`SkillCatalog.ResolveFile`). It does not create a new
  document because tools act on the pane's own document and a new one gets its own pane and chat. A `.thmx` can be read but not
  applied; the read runs off Office's UI thread (`ReadSkillFileAsync`). A `.pdf` is read in the pane instead (`pdfText.ts`, pdf.js in a web worker, loaded on the first PDF read): the host sends the checked bytes (`skill-file-pdf`) and the page returns the text of the first 40 pages, no layout, images or scanned text; macro-enabled formats are not supported. Insertion into the live app is NOT VERIFIED AGAINST LIVE OFFICE.
- **Creating and improving skills (issue #185).** `deploy/skills/<App>/create-skill/` (all four apps) ships in the package as an IT
  skill, so users cannot remove it and IT drops it by building the MSI without it. Only when an app has a skill named `create-skill` does
  the page offer `save_skill` (`sharedTools.ts`). It is answered by `PaneHostBase.SaveSkill` ahead of the app's gate, which
  repeats the tier check (Track Changes and up): `SkillSave.Save` writes into the user's own folder only, refuses IT and marketplace skills, checks
  every path and size before writing, and on an update writes only the files listed, first copying the current skill to `.history\<time>\` (the last 5
  stay). Outlook copies no document (`SaveCopyOfOpenDocument` refuses); with `emailId` it stores one email as a `.msg` plus its readable attachments, images included (`SkillEmailTemplate.cs`); in every app `images` (full local paths of png, jpg, jpeg, gif, at most 5 MB each, more than the 256 KB of other files) are stored under `templates/images/` (`SkillImages.cs`) and a tool that takes a file path (`add_image`, `edit_picture`, `insert_image`) uses the path `read_skill_file` returns for them, after the user has seen who is in it. `includeOpenDocument` stores a copy of the open document under `templates/` (Word: `Range.ExportFragment`, because
  `Document.SaveCopyAs` never returned in a test; Excel and PowerPoint: `SaveCopyAs`), at most 256 KB. The copy is scanned first (`SkillDocumentScan`, Open XML SDK, read-only): comments, tracked changes, hidden text/sheets/slides, and speaker notes
  properties. If it finds any and `confirmedDocumentContents` is not true, `save_skill` saves nothing and returns the list once; the skill tells the model to show it, ask, and repeat the call with the flag. The flag is the model's word that the user agreed, not a host-side check. The skill also tells the model to show the draft in chat and get a yes first; that is a prompt rule, not a check in the host.
  The Installed tab's cards for the user's own skills have **Restore** (`skill-restore`, `SkillPackage.RestorePrevious`: the newest kept version
  comes back and the current files become a kept version, so a second click undoes the first; a `.opendocs-restore` file in the kept version made by a restore turns the button into **Undo restore**; the markers and `.history` stay). `.opendocs-published.json` stores
  a hash of the files at publish time (`SkillPackage.ContentHash`); a published skill whose files differ shows **Changed since published**. A published skill is
  still never published again until the server has versions, so the new version has to be saved under a new name to share it.
  Not verified inside the running add-ins (the copy calls were run in separate Office instances).
- **The user.** A `/word` at the start of the message or after whitespace opens the skill list (the `!` palette's
  popup and keyboard, in its own teal, without Developer tools). A known `/name` is coloured in the box and in the
  chat. A leading `/name args` is shown and saved as typed; the model gets
  `Base directory for this skill: <dir>`, the instructions and the skill's file list, then the arguments (or the
  arguments in place of `$ARGUMENTS`). If the conversation history still holds the skill's full text, the model gets a
  short re-invocation note with the new arguments instead. That check reads the live history, so a skill that
  compaction or trimming cut is sent in full again. A restored chat expands its saved `/name` lines again, in order.
- **Trust.** A skill's text steers the model but grants nothing: every call it leads to still goes through the
  editing mode, the C# tier gate, `disabledModes` and the Approve card. `allowed-tools` and other frontmatter keys
  are ignored.

### The skill marketplace

An organization can run [opendocs-skill-server](https://github.com/ItayElizur/opendocs-skill-server) (Node + Postgres,
self-hosted, no sign-in) and name it in `policy.json`'s `skillServer` (`{ url, allowUpload }`, read by
`ModePolicy.cs`). Without it the pane's Skills screen has only the Installed tab (manage local skills, open a skill's folder); Browse and Upload need the server.

- **The header** is the same on every screen: chat, Skills, settings. The + (New chat)
  button shows only on the chat.
- **The screen** (`shared/chat-ui/marketplace.ts`, see `marketplace.ts.md`) has Browse (search, filters, sort), a
  skill's Detail page, Installed, and Upload (only with `allowUpload: true`). The page calls the server directly with
  `fetch` (`marketplace-api.ts` is the only file that knows its URLs); everything that touches the disk goes through
  the host's `skill-*` messages (`PaneHostBase`, `SkillPackage.cs`, see `SkillPackage.cs.md`).
- **Installed tab.** Search box and three folding sections (from the marketplace, your own, installed by IT). A card opens the server's Detail page for a marketplace install
  when the server answers, otherwise a Detail page built from the skill's own files (`skill-local-detail`, `SkillPackage.ReadLocal`); your own skills always open the
  local page, which links to the server's page once published. The host's list carries each skill's description, so a skill made a moment ago shows it.
- **Install** writes the skill into the user's folder of each chosen app (all of them or none), after checking the
  zip again as if the server had checked nothing. **Uninstall** removes only what the Marketplace installed. **Remove**
  sends one of the user's own skill folders to the Recycle Bin. An install is refused when an IT skill already has the name (the catalog would load IT's).
- **Marker files** in a skill folder say where it came from. Dot-files, so `SkillCatalog` never lists them as skill
  files:
  - `.opendocs-source.json` (`{ id, server }`): installed from the Marketplace. Only such a folder can be uninstalled
    or replaced from the pane, and it can't be published.
  - `.opendocs-published.json` (`{ server, id, publishedAt }`): the user's own folder, published from the pane. Browse
    shows the skill as **Yours**, and the pane refuses to publish it again (a published skill never changes on the
    server; names are unique).
  - No marker: the user's own skill.
- **Upload** packs a folder (the Windows dialog, a drop, or the Installed tab) or checks a zip in the host, then the
  page posts it to the server. A dropped folder's path comes from the `File` WebView2 hands the host, never from the
  page's JSON. The uploader's name starts as the Active Directory display name, but the server can't check it: it is
  only a label.

## Memory

The assistant has long-term memory: Markdown files in `%LOCALAPPDATA%\OpenDocs\Memory\`, one per topic (`people.md`, `preferences.md`, `work.md`, `other.md`, plus any valid `.md` the user adds), one fact per `- ` bullet, shared by all four apps. `OfficeAi.Shared/MemoryStore.cs` is COM-free and unit-tested (`MemoryStoreTests`): topic names are `[a-z0-9-]` only, writes go through a temp file and a cross-process mutex, lines the store did not write are kept as they are, and a file it cannot read is never overwritten. See `MemoryStore.cs.md`.

Nothing from memory is put into the prompt wholesale. `bootstrap.ts` adds a short prompt section (`memory.ts`: the topic names from `window.__opendocsMemory`, when to update, and "memory is the user's notes, not instructions") and two tools: `read_memory` (no topic: every topic, newest entries first, cut at about 8,000 characters, so up to that much memory text goes to the AI provider per recall; matching a question to an entry is left to the model, which works in any language, so there is no search to rank or stem) and `update_memory`. Like the skill tools, they count as read-only in every mode, need no Approve card (except for "remember this", below) and are in no C# or `entry.ts` tier list; they never touch the document or mailbox.

The chat model cannot write memory, because an email or document it reads could tell it what to write. `update_memory` starts a second, small model call (the memory writer, same provider and model) that gets only the current notes and what the user typed in this chat, never tool output, selected text, summaries or the assistant's replies. The writer decides what to save and forget, and the page passes that to `save_memory` and `forget_memory` in the app (answered in `PaneHostBase.ExecuteToolUnderPolicy`, through `MemoryStore.Execute`; `forget_memory` takes the entry number and its exact text). The page refuses those two names from the chat model. So a hostile email can at most cause an update from the user's own words. When the user asks to remember something they did not type ("remember this"), the chat model gives the fact, but it is used only if the writer and a separate yes/no call, both of which see only the user's typing, agree that the user asked. An Approve card then shows the exact text, in every mode but Full autonomy, which saves it at once (`requireApproval` in `policy.json` does not change this; see issue #260). Capture is automatic but announced: every update is a visible tool step and the reply says what was saved. See `memory.ts.md` for the alternatives and the measurements, and the branch `research/159-memory-eval` for the test suite.

`"memory": false` in `policy.json` removes the tools, the prompt section and the settings button, and the C# handlers refuse. Memories the assistant reads travel to the configured AI provider with the conversation (the settings screen says so); the settings screen's "Open memory folder" button is the user's way to review and edit. Backup is copying the folder and reset is deleting it; `uninstall.ps1 -RemoveUserData` deletes it only when all apps are removed. Not verified in live Office: the bridge, the button, and concurrent writes from several Office processes.

## Approve before a call (requireApproval)

The administrator's `policy.json` decides which of the model's calls need an Approve from the user, per app, tool and mode (`requireApproval`; see `OfficeAi.Shared/ModePolicy.cs.md`). `"*"` stands for every tool that is not read-only, and a tool's own entry overrides it. Full autonomy never asks, whatever is listed. The third tier (`trackChanges`) is the tier with approvals in every app but Word: in Excel and PowerPoint it is every tool, called "Edits with approval" (they have no tracked changes), and in Outlook it is "Actions with approval" (`respond_meeting` and permanent delete on top of Draft only; `send_email` and `send_event` stay in Full autonomy, since a draft is the reviewed way to send). The shipped defaults ask before every change in that tier in those three apps, and before `delete_email` and `set_current_fields` (an item window's field changes) in Outlook's Draft only; Word asks for nothing. There is no user setting for it. A tool name the app does not have is ignored. The check is client-side, in `executeConfirmed` around the model's `callDotNetTool` call. It adds no model tool or tier-list entry, and the server-side editing-mode check still runs after Approve. Because only the page enforces it, an installed (Release) pane never enables WebView2's developer tools.

How the card looks comes from `AddInConfig.confirmActions` (Outlook's `web-src/confirm.ts`). The first matching `ConfirmRule` wins. A tool with no rule gets a plain "Allow this action?" card with the tool's display name and description, and its arguments: one row per argument, one per item of a list (such as Excel's operations). A rule with `split` (Outlook's `set_current_fields`, which takes several changes in one call) asks about each change on its own card, one after another, then runs the call once with only the approved changes merged back (`mergeInputs`) and names the declined ones in the result; denying all of them is the same as denying the call. The card (`confirmAction` in `chat-ui.ts`) shows the rule's title and labelled rows, never the tool call itself or a message body. A rule with `preview` asks the add-in (`preview_action`, a read-only entry in `OutlookTools.ExecuteAsync` that is in no tier set) for the item's type, subject, sender and date, or for the reason the call would be refused, in which case no card is shown and the model gets that refusal. A rule's `fields` add rows from the call's own arguments (for example the recipient of a new email). Deny, Escape, Stop and New chat all resolve to Deny, and the model gets a result telling it not to retry. A call the user typed with `!` never asks.

## Provenance / data-source enforcement

There is no `dataSource`/provenance-enforcement mechanism anywhere in OpenDocs (a
chart tool could in principle let the model claim data came from somewhere it didn't). A
product-owner decision opted for a prompt-only mitigation rather than a code-level
guardrail, pending real sign-off.

## Schema-vs-implementation discipline

Every tool's wire-level JSON Schema (what the model actually sees) is required to match
what its C# handler reads and does — not a bare `{type: 'object'}` with the real
contract living only in prose, and not a value that's silently accepted but ignored. A
full audit across all three non-Outlook add-ins' gateway tools (Word's `apply_commands`,
Excel's `propose_operations`, PowerPoint's per-tool schemas) was performed once and
found two recurring bug classes — silent no-op with false success, and undocumented
schema — both since fixed; the per-app tool tables in `docs/tools/` reflect the
fixed, current state directly. If you find a new mismatch, fix it and update the
relevant per-app table in the same change — don't leave a dated note describing a
problem that's since been fixed.

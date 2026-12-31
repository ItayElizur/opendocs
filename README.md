# OpenDocs

**AI that works directly inside Microsoft Office.**

OpenDocs puts an AI chat panel inside **Word, Excel, PowerPoint, and Outlook**. Describe what you want in plain language, and OpenDocs performs the operation directly in the Office application you already have open.

It doesn't export your document, modify a copy, or replace Office with a web editor.

**It operates on the actual Office document through the native desktop object model.**

So when OpenDocs adds a table, you get a real Word table. When it edits a presentation, it edits the actual slides and slide masters. When it makes a change with Track Changes enabled, you get normal tracked changes. And when you press **Ctrl+Z, Office undoes the change normally.**

---

## See what it can do

### Word

> **"Go through section 3 and leave a comment on every sentence that makes a claim without a source."**

OpenDocs can comment without changing the underlying text.

> **"Rewrite the executive summary to half the length, with Track Changes on."**

Review the result exactly as you would review a colleague's edits.

> **"Add a table of contents and fix the heading levels."**

OpenDocs creates a real Word table of contents that behaves like one.

### Excel

> **"Build a pivot table of revenue by region and quarter, plus a margin column."**

Create and manipulate real Excel pivot tables, including calculated fields.

> **"Chart this range as a stacked column and put it next to the summary."**

Work with charts and worksheet layout directly.

> **"Add data validation to column D so only the values in the Status list are accepted."**

Make structural changes to the workbook, not just changes to cell contents.

### PowerPoint

> **"Replace the logo on the slide master and move the footer text to the left."**

Edit the master itself so the change applies across the presentation.

> **"Copy the pricing table from slide 4 to slides 7 and 9, same formatting."**

Manipulate slides and their objects directly.

> **"Add speaker notes to every slide from the bullet points."**

Work with presentation content beyond what is visible on the slide.

### Outlook

> **"Find the emails from last week about the Berlin contract and summarize them."**

Search and work with your actual Outlook mailbox.

> **"Find a 30 minute slot for me, Dana and Sam on Thursday or Friday and draft the invite."**

OpenDocs can prepare the meeting while leaving the final send action under your control.

> **"Draft a reply declining the second meeting and suggesting next week."**

Work with email as part of the same AI workflow.

---

## Why OpenDocs?

### Native Office, not Office in a browser

Most AI Office integrations are built around **Office.js** and a web-based task pane.

OpenDocs takes a different approach: its VSTO add-ins communicate with the installed Office applications through **COM**, the same interface used by Office automation and macros.

That gives OpenDocs access to capabilities that are difficult or impossible to expose through a browser-based Office integration, including things such as:

* Word comments and Track Changes
* Real Word tables and tables of contents
* Excel pivot tables and calculated fields
* PowerPoint slide masters
* Presentation objects and formatting
* Outlook mailbox and calendar operations

The result is important:

**The AI is operating Office itself, rather than creating an approximation of Office functionality.**

---

## One AI interface across Office

OpenDocs provides the same chat experience across:

**Word · Excel · PowerPoint · Outlook**

A shared interface, provider configuration, and permission model let you move between applications without learning a different AI tool for each one.

---

## Built for local and web-gapped environments

OpenDocs is particularly well suited to **web-gapped, restricted, and on-premises environments** where sending documents or conversations to cloud services is not an option.

The application runs entirely on the user's Windows machine, with **no OpenDocs server or internet connection required**. The AI provider can be hosted locally or inside your organization's network, including an OpenAI-compatible endpoint backed by a self-hosted model such as **vLLM**.

OpenDocs deliberately does not depend on built-in web search, image generation, or external media services. Its file tools operate on local files, and the only AI traffic is the request to the provider you configure.

This makes it possible to deploy the complete workflow inside a closed environment.

**Your Office documents stay in your environment, and you choose where the AI model runs.**

This is especially useful for organizations with strict **data residency, security, or network-isolation requirements**.

---

## Built with safety boundaries

AI that can modify documents needs more than a chat interface.

OpenDocs has explicit **editing modes** that control what the AI is allowed to do.

| Mode              | What the AI can do                                   |
| ----------------- | ---------------------------------------------------- |
| **Read Only**     | Inspect information without modifying Office         |
| **Comment Only**  | Add comments without changing document content       |
| **Track Changes** | Make edits through Office's tracked-change mechanism (Word) |
| **Edits with approval** | Excel and PowerPoint, which have no tracked changes, in place of Track Changes: any edit, each one waiting for your approval |
| **Full Autonomy** | Perform the operations allowed by the application    |

Outlook has its own corresponding modes:

| Mode                   | What the AI can do                                |
| ---------------------- | ------------------------------------------------- |
| **Read Only**          | Inspect mailbox and calendar information          |
| **Draft Only**         | Create drafts without sending                     |
| **Actions with approval** | Answer meetings and delete permanently, on top of Draft Only; asks for your approval as your organization's policy sets |
| **Full Autonomy**      | Perform the operations allowed by the application |

These aren't merely UI settings.

The chat client only exposes tools permitted by the current mode, and the add-in independently enforces the same restriction.

**A prompt cannot simply ask the model to bypass the selected permission level.**

---

## Use the model you want

OpenDocs is not tied to a single AI provider.

It supports providers including:

* Anthropic
* OpenAI
* Gemini
* DeepSeek
* OpenAI-compatible endpoints
* Self-hosted models such as **vLLM**

Choose the provider from the settings interface and test the connection.

This makes OpenDocs suitable both for cloud-based models and for organizations that need to run models **inside their own infrastructure**.

---

## No cloud service required

OpenDocs is designed to run directly on the user's machine.

There is:

* **No OpenDocs backend**
* **No Docker container required**
* **No hosted web application**
* **No external search service**
* **No required internet connection**

The only external communication is with the AI provider you configure, which can itself be hosted entirely inside your network.

---

## Simple deployment

OpenDocs is distributed as a signed package with a PowerShell installer.

Installation is:

* **Machine-wide by default**, so every user of the computer gets the add-ins (one administrator-elevated install), with a **per-user, no-administrator** option
* **No internet connection required**
* **No server to operate**

The installer checks for the required Office/.NET/WebView2 components, registers the add-ins for the whole computer or just the current user.

---

## How it differs from other Office AI add-ins

There are already open-source projects that add AI to Microsoft Office. OpenDocs takes a different approach in several important ways.

### Desktop object model instead of Office.js

Office.js runs inside a web view and exposes only part of what desktop Office can do.

OpenDocs uses the native desktop object model through COM, providing access to functionality such as pivot calculated fields, slide masters, and shared calendars.

### All four major Office applications

Many alternatives focus on Word, or Word + Excel + PowerPoint.

OpenDocs covers:

**Word · Excel · PowerPoint · Outlook**

All four share one chat interface, one provider configuration, and one permission model.

### No hosting infrastructure

Some alternatives require a Docker container, Python backend, CDN-hosted page, or separately deployed service.

OpenDocs runs on the user's machine.

### Permissions are actually enforced

Many tools provide a UI setting that controls how much freedom the AI appears to have.

OpenDocs enforces the selected mode in the add-in itself. The AI cannot simply request a tool that the current mode does not permit.

### No built-in internet features

OpenDocs intentionally leaves out built-in web search and other external services.

That makes it a natural fit for **closed, restricted, and web-gapped environments**.

### General purpose

OpenDocs is not built around a single profession, workflow, or company's backend.

It is a general-purpose AI interface for desktop Microsoft Office.

The trade-off is deliberate: **OpenDocs currently runs on Windows with desktop Office.**

---

## Architecture

At a high level, each Office application has its own VSTO add-in. A shared WebView2-based chat interface communicates with a shared AI/provider layer, while application-specific tools translate AI requests into operations on the native Office object model.

```text
                         ┌─────────────────────┐
                         │     AI Provider     │
                         │                     │
                         │ OpenAI / Anthropic  │
                         │ Gemini / vLLM / ... │
                         └──────────┬──────────┘
                                    │
                           Shared provider layer
                                    │
                         ┌──────────▼──────────┐
                         │     Chat / Agent    │
                         │      WebView2       │
                         └──────────┬──────────┘
                                    │
                         Shared tool protocol
                                    │
             ┌──────────────────────┼──────────────────────┐
             │                      │                      │
       ┌─────▼─────┐          ┌─────▼─────┐          ┌─────▼─────┐
       │   Word    │          │   Excel   │          │PowerPoint │
       │   VSTO    │          │   VSTO    │          │   VSTO    │
       └─────┬─────┘          └─────┬─────┘          └─────┬─────┘
             │                      │                      │
             ▼                      ▼                      ▼
        Word COM                Excel COM             PowerPoint COM

                              ┌─────────────┐
                              │   Outlook   │
                              │    VSTO     │
                              └──────┬──────┘
                                     │
                                     ▼
                                Outlook COM
```

The repository contains:

* `WordAiAddIn/` — Word integration
* `ExcelAiAddIn/` — Excel integration
* `PowerPointAiAddIn/` — PowerPoint integration
* `OutlookAiAddIn/` — Outlook integration
* `OfficeAi.Shared/` — shared C# logic and tool protocol
* `OfficeAi.Shared.Tests/` — unit tests for shared pure logic
* `shared/chat-ui/` — shared chat interface
* `shared/web-src/` — shared agent/provider and WebView2 infrastructure
* `deploy/` — packaging and installation
* `docs/` — architecture and tool documentation
* `tools/` — repository-maintenance scripts

There is no `.sln` file. Each add-in is built individually from its own `.csproj`.

---

## Building

OpenDocs is a classic VSTO project set.

### Requirements

* Windows
* Visual Studio 2022 Community or later
* Office/SharePoint development workload
* Node.js
* Microsoft Office desktop applications
* .NET Framework 4.8
* VSTO 2010 Runtime
* WebView2 Runtime

### Build an add-in

For example:

```powershell
"C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\amd64\MSBuild.exe" `
    WordAiAddIn\WordAiAddIn.csproj `
    -t:Build `
    -p:Configuration=Debug `
    -v:minimal
```

Each add-in's TypeScript entry point is bundled with esbuild **before** MSBuild runs. The shared code's npm dependencies (the Vercel AI SDK) live in `shared/`, so install them once, along with each add-in's own:

```powershell
cd shared; npm ci; cd ..
cd WordAiAddIn; npm ci; cd ..
```

Then bundle:

```powershell
cd WordAiAddIn

node_modules/.bin/esbuild web-src/entry.ts `
    --bundle `
    --outfile=web/bundle.js `
    --alias:@officeai/agent-core=../shared/web-src/agent-core/index.ts `
    --alias:@officeai/ai-provider=../shared/web-src/ai-provider/index.ts `
    --alias:@officeai/chat-ui=../shared/chat-ui/chat-ui.ts `
    --alias:@officeai/app-shell=../shared/web-src/app-shell/index.ts `
    --target=chrome100 `
    --format=iife `
    --sourcemap
```

### Create a distributable package

Build and stage all four add-ins:

```powershell
deploy\package.ps1
```

Or package a single application:

```powershell
deploy\package.ps1 -App Word
```

The packaging script builds the Release configuration, signs the manifests, and prepares the distributable package.

### Build an MSI

`deploy\build-msi.ps1` builds the package and then `deploy\msi\OpenDocs-<version>-x64.msi` (and `-x86.msi` for 32-bit Windows), a Windows Installer package with a `policy.json` of your choice built in (`-PolicyFile`). Run elevated, it installs for all users; run without admin (double-click), for the current user only. It checks the policy with the add-ins' own parser first, and needs WiX Toolset 5 (`dotnet tool install --global wix --version 5.0.2`). For IT departments, [`docs/it-deployment.md`](docs/it-deployment.md) explains installing with the MSI, setting the policy, upgrades and removal.

### Install

`deploy\install.ps1`, run from the resulting package on the target machine, checks for:

* .NET Framework 4.8
* VSTO 2010 Runtime
* WebView2 Runtime

It then registers the add-ins (the signing certificate is only trusted if you pass `-TrustCertificate`). **No internet access is required.**

| Command | Scope | Needs admin |
|---|---|---|
| `.\install.ps1` | **Every user of the computer** (default): files in `C:\Program Files\OpenDocs`, registered under `HKLM` | Yes - an elevated PowerShell |
| `.\install.ps1 -CurrentUser` | The current user only: files in `%LOCALAPPDATA%\Programs\OpenDocs` (the same place as the MSI), registered under `HKCU` | No |
| `.\install.ps1 -WhatIf` | Prints everything it would change and changes nothing (works without elevation) | No |

`-App Word` (or `Excel`, `PowerPoint`, `Outlook`) installs a single application. `uninstall.ps1` takes the same switches (`-CurrentUser`, `-App`, `-WhatIf`) plus `-RemoveTrustedCert`. Uninstalling keeps each user's data in `%LOCALAPPDATA%\OpenDocs\<App>\` (chats, settings, API keys, skills); `-RemoveUserData` deletes it for the account running the script (and, when all apps are removed, the assistant's memory notes in `%LOCALAPPDATA%\OpenDocs\Memory\`).

Things worth knowing:

* **Close the Office applications being installed first.** Office keeps the add-in's files locked while it runs; the script stops with a message instead of failing half way.
* **Machine-wide files live in Program Files** (not a user-writable folder) so one user cannot alter the add-in code that other users' Office will load.
* **The certificate is not trusted unless you ask (`-TrustCertificate`), and that step cannot fail the install.** With the switch, the installer trusts `OpenDocsDevCert.cer` in the store that matches the scope (computer, or current user with `-CurrentUser`), but in the configurations tested (default Office, and Office set to require signed add-ins) the add-ins load without it. If the import is refused - "Trusted Publishers: access denied" on a single machine is usually a Group Policy or permission restriction (`gpresult /h gp.html` shows which) - the script warns, says what to do, and carries on. If a policy on your machine does block the add-ins, have IT deploy `OpenDocsDevCert.cer` to Trusted Publishers through Group Policy, or run the elevated machine-wide install. A certificate imported by hand from an elevated shell only lands in the store of the account running that shell.
* **Users created after a machine-wide install** should get the add-in the first time they start Office, because the registration, files and certificate are all machine-level. This has not been tested on a second user account yet. Per-user data (chat history, settings) is created on first use in that user's own profile.
* **Asking before a call (`policy.json`, `requireApproval`).** For each app, map a tool name to the modes in which the user must click Approve before the assistant's call runs, e.g. `"Outlook": { "respond_meeting": ["trackChanges"] }`. `"*"` means every tool that changes something, and a tool's own entry overrides it (`"save": []`). Full autonomy never asks, whatever is listed. The shipped file asks before every change in the third tier of Excel, PowerPoint and Outlook (Edits with approval / Actions with approval, the `trackChanges` slot), and before `delete_email` in Outlook's Draft only too. The panel enforces this; an installed panel never opens WebView2's developer tools (F12), so it cannot be scripted around. A tool name the app does not have is ignored: getting the names right is up to IT.
* **Long-term memory (`policy.json`, `memory`).** The assistant can save facts the user tells it as notes in `%LOCALAPPDATA%\OpenDocs\Memory\` and read them back later; `"memory": false` turns that off in every app. See [`docs/it-deployment.md`](docs/it-deployment.md).
* **Turning editing modes off (`policy.json`).** The package carries a `policy.json` next to `install.ps1`, and the installer copies it to the install folder (`C:\Program Files\OpenDocs\policy.json` for all users, where only administrators can change it). It has one list per app (`Word`, `Excel`, `PowerPoint`, `Outlook`) of the modes to switch off there, e.g. `"Outlook": ["fullAutonomy"]` turns Full autonomy off in Outlook only; it stays in the menu, grayed out. The mode names are `readOnly`, `commentOnly`, `trackChanges` and `fullAutonomy` (in Outlook: Read only, Draft only, Actions with approval, Full autonomy; in Excel and PowerPoint `trackChanges` is Edits with approval). Edit the file before installing, or edit the installed copy and restart Office. A reinstall overwrites the installed copy with the package's copy. If an app or mode name is misspelled or the file is unreadable, every mode is switched off in every app, so check that the panel still has the modes you expect. `uninstall.ps1` (all apps) removes the file.
* **Switching scope:** run `uninstall.ps1` (with `-CurrentUser` if that is what you installed) first, so the add-in is not registered twice.

---

## Testing

### C# unit tests

The pure logic in `OfficeAi.Shared` is covered by the unit-test project:

```powershell
dotnet test OfficeAi.Shared.Tests/OfficeAi.Shared.Tests.csproj
```

### Chat UI tests

The shared chat UI uses Vitest:

```powershell
cd shared/chat-ui
npx vitest run
```

### Skills

Each app can have skills: folders in the Agent Skills format that Claude Code uses (a `SKILL.md` with a name, a
description and instructions, plus any references, templates or images). Type `/` anywhere in the message box
to list them, pick one with the arrow keys and Tab, add any arguments, and press Enter. The chat shows what you
typed; the assistant gets the skill's instructions. The assistant can also load a skill by itself when your request
matches its description. A skill mentioned after other text runs without arguments, and its instructions
go before your message. IT installs skills for everyone (see [`docs/it-deployment.md`](docs/it-deployment.md));
your own go in `%LOCALAPPDATA%\OpenDocs\<App>\Skills\<name>\SKILL.md` (for example `OpenDocs\Word\Skills\`) and appear after Office restarts.

A skill can also hold Word, Excel and PowerPoint files (`.docx`, `.xlsx`, `.pptx`) Office themes (`.thmx`) and PDFs (text only). The assistant reads a bounded text description of one (structure and example content; comments, hidden content and notes are left out), and in Word, Excel and PowerPoint can add a template to the open document, then fill it with your content. That description is sent to your configured AI provider like other document context; the file is never uploaded, and macro-enabled files are not supported.

### Running a tool without the model

The assistant can ask you to Approve or Deny a call before it runs. Your administrator's `policy.json` decides when: by default Excel and PowerPoint ask before every edit in Edits with approval, Outlook asks before every action in Actions with approval and before deleting a message in Draft only, and Full autonomy never asks. The card shows what is about to happen (for Outlook, the message's subject, sender and date).

For local testing there is a direct tool-call palette, off by default. Turn on **Developer tools** in the full settings view, then type `!` at the start of the message box. A list of the app's tools opens and filters by name prefix (arrow keys, Tab to complete, Esc to close). Typing `(` after a name shows its signature, and a warning if the name is unknown or the current editing mode does not offer the tool. Enter on `!tool_name({ ...json... })` runs the call through the same bridge the model uses, so the editing-mode gate still applies, and the exchange stays in the conversation like any other tool call. It needs no AI provider or key.

### COM integration testing

There is **no automated test coverage for the COM-calling code itself** (`*Tools*.cs`).

That layer needs to be exercised against a live Office application. The individual application documentation records the current verification status of its tools, including any functionality that has not yet been confirmed against live Office.

---

## Documentation

* **[`docs/architecture.md`](docs/architecture.md)** — how the COM/WebView2 bridge, shared provider/transport layer, and editing-mode gating work.
* **[`docs/it-deployment.md`](docs/it-deployment.md)** — for IT: installing with the MSI, the administrator policy (`policy.json`), upgrades and removal.
* **[`docs/tools/`](docs/tools/)** — detailed reference for the AI tools available in Word, Excel, PowerPoint, and Outlook.
* **[`CLAUDE.md`](CLAUDE.md)** — guidance for AI coding agents working in this repository.

---

## Project status

OpenDocs is an active project. The COM tool layer is continuously being expanded and validated against live Office applications.

If you are interested in **AI that operates the real desktop Office environment rather than approximating it through a web interface**, especially in **local, on-premises, restricted, or web-gapped environments**, OpenDocs is designed for exactly that use case.

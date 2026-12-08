# DataPaths.cs

Where one Windows user's OpenDocs data lives (issue #147), and how older data gets there.

## Program and data are separate

| | Where | Replaced by |
|---|---|---|
| Program (add-ins, `policy.json`, IT skills) | `Program Files\OpenDocs` (all users) or `%LOCALAPPDATA%\Programs\OpenDocs` (one user: the MSI and `install.ps1 -CurrentUser`) | every install, upgrade and uninstall |
| Data | `%LOCALAPPDATA%\OpenDocs\<App>\` | nothing; `uninstall.ps1 -RemoveUserData` deletes it |

`<App>` is `Word`, `Excel`, `PowerPoint` or `Outlook`, the names `policy.json`, the skill server and `SkillPackage.Apps`
use. Inside: `Skills\`, `ChatHistory\`, `DocSettings\`, `secrets.bin` (DPAPI, bound to the Windows user, not the
path), `WebView2\` (the pane's browser profile: cache and the page's local storage), and for Outlook `Attachments\`.

This follows Windows' Known Folders (per-user programs in `%LOCALAPPDATA%\Programs`, data elsewhere) and what other
programs do (VS Code: `Programs\Microsoft VS Code` and `%APPDATA%\Code`). Local, not roaming `%APPDATA%`: the WebView2
profile is large and the DPAPI secrets only open on this machine anyway.

## Moving older data

Before this, data was in `%LOCALAPPDATA%\<App>AiAddIn\` (chats, settings, keys, WebView2, attachments) and
`%LOCALAPPDATA%\.opendocs\<App>AiAddIn\Skills\`. The first `DataPaths.For` of an app in an Office process moves each
of those items into the new folder with `Directory.Move` / `File.Move` (same volume, so a rename), then deletes the
old folders if they are left empty. Every store gets its path from `For`, so the move always happens before the first
read.

- It never merges or overwrites: if the new folder already has that item, the old one stays where it is (logged).
- An item that can't be moved (a file in use by another Office process) stays where it was and is not retried; the app
  creates a new, empty one. The old data is not lost, only not shown. For WebView2 this costs the page's local settings.
- `%LOCALAPPDATA%\OpenDocs` may still hold an old `install.ps1 -CurrentUser` program (`WordAiAddIn\`, `policy.json`,
  `skills\`). Those names don't collide with the data folders; `install.ps1 -CurrentUser` and `uninstall.ps1 -CurrentUser`
  remove them.

Tests (`DataPathsTests`) run `Migrate` against a temp folder standing in for `%LOCALAPPDATA%`; calling `For` with a
real add-in name from a test would move the developer's own data.

Not verified against live Office: the move at first start of a real pane, and WebView2 opening its moved profile.

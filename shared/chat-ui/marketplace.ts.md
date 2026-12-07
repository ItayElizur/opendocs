# marketplace.ts

The Marketplace screen (issue #137): Browse, a skill's Detail page, and Installed. It is mounted by `bootstrap.ts` only
when the administrator's `policy.json` names a `skillServer` (and the host says which app the pane runs in). Without
one, the header has no marketplace button and nothing here runs.

## Who talks to whom

- **The skill server**, over HTTP, only through `marketplace-api.ts`: list, detail, categories, and the archive
  download. Every call gives up after 10 s (`TIMEOUT_MS`), so a dead server shows "Can't reach the skill server"
  with Retry instead of a spinner forever. The chat never waits on the server.
- **The add-in host**, through the `host` object `bootstrap.ts` passes in (`installSkill`, `uninstallSkill`,
  `listInstalledSkills` in `bridge.ts`, answered by `PaneHostBase` / `SkillPackage.cs`). This file never touches
  `chrome.webview`, which keeps it testable with plain fakes (`marketplace.test.ts`).

The page downloads the zip and passes it to the host as base64 with the server's `X-Skill-Sha256`. The host checks the
checksum and the zip again (it trusts nothing the page or the server says) and writes all apps or none.

## What a card's button says

The button speaks for the app this pane runs in. From the installed list:

| Status | When | Button |
|---|---|---|
| it | IT installed a skill of that name on this computer | Installed by IT (disabled) |
| na | the skill doesn't list this app | Not for Word (disabled) |
| installed | a marketplace install of this same id | ✓ Installed |
| yours | your own folder that you published as this id (`.opendocs-published.json`) | ✓ Yours |
| replace | the name is taken here by something else: your own skill, or another marketplace id | Replace… (opens Detail) |
| install | nothing of that name here | Install |

"Replace…" never replaces from the card: it opens the Detail page, which says what is there and what installing
does, so a skill the user made by hand is never overwritten by one click.

The host lists IT (machine) skills for the current app only, so "Installed by IT" is only known for this app. In
Detail, the other apps' checkboxes can't show it; an install there still works, and the machine skill keeps winning
in that app (SkillCatalog loads machine skills first).

## After an install or uninstall

`onSkillsChanged` calls the shell's `skillsChanged()`: the chat's "start a new chat" banner, and the next New chat
reloads the page with the new skills (see `WebViewBridgeHost.cs.md`). The banner is hidden while the marketplace is on
screen and appears when the user goes back to the chat.

## Search

Typing waits 250 ms after the last key. `#word` searches by tag. Each list request has a number; an answer that
arrives after a newer request started is dropped, so a slow first search can't overwrite a later one. Paging is 20 at a
time ("Show more").

## Not verified against live Office

Tested in jsdom only (`marketplace.test.ts`, and the end-to-end install → banner → New chat test in
`bootstrap-skills.test.ts`). Not yet run in a real task pane against a real skill server: layout at real pane widths,
WebView2's CORS/mixed-content handling of the server, and large (MB-size) downloads through `PostWebMessageAsJson`.

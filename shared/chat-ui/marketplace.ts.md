# marketplace.ts

The Skills screen (issues #137, #188): Browse, a skill's Detail page, Installed and Upload. It is mounted by `bootstrap.ts`
whenever the host says which app the pane runs in. Without a skill server in `policy.json` (`"skillServer": null`, or a
missing or empty `url`) it has only the Installed tab: no Browse, no Upload, no Detail page, and nothing here calls a server.
With a server, the screen opens on the tab the user last used (`localStorage` key `opendocs.skills.tab`, one per app
because each pane has its own browser storage; Browse or Installed, never Upload), falling back to Browse. If the server
is down, Browse shows "Can't reach the skill server" and Upload says so and is disabled; Installed works as before.
Installing a marketplace skill whose name an IT skill already has is refused (`skill-install`, code `exists`): IT's skill wins in the catalog, so the install would never run.

The Installed cards have **Open folder** (`skill-open-folder`: the host opens the user's folder for that skill, or IT's,
in Explorer; the page only names the skill).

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

How the add-in knows: a marketplace install writes `.opendocs-source.json` (the skill's server id) into the skill
folder, and publishing your own folder writes `.opendocs-published.json`. The page only reads the host's list of those;
nothing identifies the person.

## Install and uninstall follow the ticks

Detail's "Install in" checkboxes decide both buttons: Install acts on the ticked apps that don't have this skill (or
have another of that name: Replace), Uninstall on the ticked apps that have it from the marketplace ("Uninstall from
Word" / "from 2 apps"). Only this app is ticked when the page opens, so neither button reaches another app by
surprise. The Installed tab's Uninstall is for this app only.

## After an install or uninstall

The result line under the button ("Installed in Word…", "Removed from Word.") is stored as a string key and its apps,
and translated when drawn, so it follows a language change. It stays until the next install or uninstall of that skill.

`onSkillsChanged` calls the shell's `skillsChanged()`: the chat's "start a new chat" banner, and the next New chat
reloads the page with the new skills (see `WebViewBridgeHost.cs.md`). The banner is hidden while the marketplace is on
screen and appears when the user goes back to the chat.

## Search, filters and sort

The screen opens on this app's skills (the app chip of the pane's app). "Clear filters" goes back to exactly that,
and a tag click searches the tag within it; choosing "All apps" or another app is the user's own step. So "filtered"
means anything different from that start view. The app and category chips are folded under "More filters" (closed
at first); the button shows how many of them differ from the start view. Sort is three joined pills (Popular, New,
A–Z), not a drop-down.

Typing waits 250 ms after the last key. `#word` searches by tag. Commas separate alternatives: `pivot, recap` finds
either (the server ORs the comma parts; spaces inside one part still mean all of those words). `#tags` in the list
go to the server's tag filter, which ORs them too, but a search that mixes words and tags needs both to match,
because the server ANDs its `q` and `tag` filters. Each list request has a number; an answer that
arrives after a newer request started is dropped, so a slow first search can't overwrite a later one. Paging is 20 at a
time ("Show more").

## Fresh data

The list on screen is from the last request. It is asked for again on Back from a skill, each time the screen is
opened again, and with the ↻ button beside the search box (which also retries the categories and the installed list); the old list stays
until the answer, and the ↻ spins meanwhile. A server that has gone away then shows "Can't reach the skill server".
A skill's Detail page that can't load for that reason shows the same message, with Retry for that skill.

## Installed tab

A search box (name and description, all words) and three sections, "From the marketplace", "Your own" and "Installed by IT", each a
secondary title with a line above it that folds on click (the folds last while the screen is open). A card has no source badge: its
section is the source. Its buttons (Open folder, Upload, Remove or Uninstall) sit in a row under the text, so the name has the full width.
A card opens a Detail page: the server's when the skill has an id there and the server answers, otherwise a page built from the local
files (`skill-local-detail`: instructions, file list, where it came from, Open folder, Remove or Uninstall, and "View in marketplace"
when the server answers). So your own skills, and marketplace skills while the server is off or down, have a Detail page too. The tab
has its own ↻, which reads the installed list again. While the server is down, Upload shows the same "Can't reach the skill server"
screen as Browse instead of its form.

Your own skills with kept earlier versions have **Restore** (`skill-restore`; it is its own undo, so it does not ask). After a restore the button reads **Undo restore** (the host marks the version a restore kept), and a note under the buttons says what happened. The card shows a short "Changed since published" line; the full explanation is on the skill's local Detail page, which an own skill always opens first (it has "View in marketplace" once published). The description comes from the host's installed list, so a skill made a moment ago shows it before the next New chat. A published skill
whose files changed since it was published says so (`changed` in the installed list: a hash in `.opendocs-published.json`).

Uninstall and Remove ask once more, in a strip under the card (or under the Detail box), never beside the buttons,
which would squeeze the skill's name. Your own skills have Remove instead of Uninstall. It asks ("Move to Recycle Bin") and the host
(`skill-remove`, `SkillPackage.RemoveOwn`) moves the folder to the Recycle Bin rather than deleting it, because a
hand-made skill may exist nowhere else.

## Not verified against live Office

Tested in jsdom only (`marketplace.test.ts`, and the end-to-end install → banner → New chat test in
`bootstrap-skills.test.ts`). Not yet run in a real task pane against a real skill server: layout at real pane widths,
WebView2's CORS/mixed-content handling of the server, and large (MB-size) downloads through `PostWebMessageAsJson`.

## Upload (only with `allowUpload`)

One form with every field visible: the skill (a folder through the Windows dialog, a dropped folder or .zip, a
chosen .zip, or the Installed tab's Upload on one of your own skills), Works in, Categories (at least one), Tags (the
server's rule: 2 to 32 letters of any script, digits or hyphens, at most 8; text still in the box when you press
Publish counts; added tags show below the box), and your name. The tag and name boxes are `dir="auto"`, so they turn
right to left as soon as they hold Hebrew.

"Your name" starts as the user's Active Directory display name (`skill-whoami`, `UserPrincipal.Current`, looked up
off the UI thread), unless the user typed one first. It is still only a label: the server has no sign-in, so it can't
check the name.

A dropped folder can't be read by the page. A dropped `.zip` is read in the page as before; anything else (a folder
arrives as a `File` too) is sent to the host with `postMessageWithAdditionalObjects`. `WebViewBridgeHost` takes the
path from WebView2's `CoreWebView2File` (never from the page's JSON) and, if it is a folder, the host packs it like a
picked folder. The first try used `DataTransferItem.getAsFileSystemHandle()` to tell a folder from a file; calling it
crashed the pane in Office (the zip drop too), so it is not used.

The host's refusals (no SKILL.md, from the marketplace, too large...) arrive as a code and an English message. English
shows the message; Hebrew has its own text per code (`host_<code>` in `marketplace-strings.ts`).

The host packs and checks the skill (`SkillPackage.PackFolder` / `CheckUploadZip`). The page then asks the server
`GET /skills?name=` and refuses a taken name on the preview card, before the user fills anything else in. If that
check can't reach the server it says nothing: the POST still gets the server's own 409. A skill already published from
that folder is refused too: a published skill can't be changed.

After a folder upload, `skill-mark-published` writes the marker, so Browse shows the skill as **Yours ✓**. A zip
upload has no folder to mark. If marking fails, the skill is still published; only the badge is missing.

The folder dialog is a modal `FolderBrowserDialog` owned by the Office window. `PaneHostBase` opens it after the
WebView2 message handler returns (`BeginInvoke`), because a modal loop inside a WebView2 event handler can deadlock.
Not verified against live Office: the dialog's owner and start folder, and dropping a file on the pane in WebView2.

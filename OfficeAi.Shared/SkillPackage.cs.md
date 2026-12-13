# SkillPackage.cs

Installs skills from the organization's skill server (ItayElizur/opendocs-skill-server) into the user's own skills
folders (`SkillCatalog.UserRoot`, one per app) and removes them again. `PaneHostBase` calls it for the page's
`skill-install`, `skill-uninstall`, `skill-remove` and `skills-installed` messages and answers each with one `skill-reply`
(`{ requestId, ok, data }` or `{ requestId, ok: false, code, error }`).

## Why the zip is checked again here

The server already checks every upload, but this end does not trust it: the server may be old, misconfigured or not
the one IT meant, and the bytes crossed a network. `ReadZip` makes the same checks the server does (the server's
`src/skill/archive.ts`): no path with `..`, a root, a drive letter, `:` or NUL, and no name ending in a dot or a space
(Windows drops those, so `SKILL.md.` would be written over the `SKILL.md` that was checked; `Path.GetFullPath` drops
them too, so the "inside the folder" check would not notice); no links (Unix mode in the high bits of
`ExternalAttributes`); no path twice, also not in another case (Windows would make them one file); at most 200 files
of at most 256 KB each and 10 MB in all, counted while inflating so a header that lies about a size gets nowhere;
`SKILL.md` at the root. Dot-entries and `__MACOSX` are dropped. `Install` then checks the sha256 the page got from the
server's `X-Skill-Sha256`, and that `SkillCatalog.Parse` accepts `SKILL.md` with exactly the name the page asked for,
so the folder name is always a valid skill name and never a path.

## All or nothing, and never half a skill

A skill can be installed into several apps at once. Everything that can be refused (checksum, zip, name, a folder
already holding a different skill) is checked for every app before the first folder is written, so a refusal leaves
nothing behind.

Each app's folder is written as `.tmp-<guid>` next to the target, then swapped in: the old folder is renamed to
`.old-<guid>`, the new one renamed into place, and the old one deleted. If the second rename fails the old folder is
moved back. A folder whose files are open (an antivirus scan, an editor) makes the first rename fail, and the old
skill stays as it was. `SkillCatalog` never loads dot-folders, so a temp folder left by a crash cannot load, and
would not shadow the real one (`.` sorts first, and the first folder with a name wins).

## Markers

- `.opendocs-source.json` `{ server, id, sha256, installedAt }`: written by `Install`. It makes the folder a
  marketplace skill: the pane may replace or uninstall it, and the Marketplace knows its id.
- `.opendocs-published.json` `{ server, id, ... }`: written after the user publishes their own folder (Upload). The
  folder stays the user's own; the marker only tells the Marketplace "this one is yours".

Both start with a dot, so `SkillCatalog.ScanFiles` never lists them and the model never sees them.

## What the pane may delete

Only folders with `.opendocs-source.json`. A folder the user made (no marker) is refused with `not_marketplace`, and
`Install` refuses to overwrite one (`exists`) unless the page passes `replace: true` after asking the user. The name
is checked with `SkillCatalog.IsValidName` first, so `..\x` never reaches `Path.Combine`. Like `Install`,
`Uninstall` is all apps or none: every folder is checked before the first is deleted.

`RemoveOwn` is the other way round: it takes only a folder without the marketplace marker (the user's own) and sends it
to the Recycle Bin (`Microsoft.VisualBasic.FileIO.FileSystem.DeleteDirectory` with `SendToRecycleBin`), so a mistaken
Remove can be undone. A linked folder is refused; the installed list never shows one.

`SafeDelete` walks the tree itself and removes a junction or symlink as a link, never descending into it: a junction
the user put inside a skill folder (pointing at their Documents) loses only the link.

## Upload: packing the user's own skill

`PackFolder` reads a folder the way `SkillCatalog` would load it (dot-entries and links skipped, the same per-file,
file-count and total limits) and zips it with `SKILL.md` at the root. It refuses a folder with the marketplace
marker: only skills the user made can be published. A folder published before keeps working, and `PublishedId` tells
the page to say "you already published this" instead of offering Publish again.

`CheckUploadZip` runs a zip the user chose through the same entry checks as an install, then re-packs it. It also
accepts a zip whose only top-level entry is a folder holding `SKILL.md`, because that is what Explorer's "Send to >
Compressed folder" makes.

Because the zip has no folder around `SKILL.md`, the name can't fall back to the folder name (which `SkillCatalog`
allows). `Pack` parses with an empty folder name, so a `SKILL.md` without `name:` is refused here with the same
message the skill server gives, before anything is sent.

`MarkPublished` writes `.opendocs-published.json`. `PaneHostBase` calls it only for a folder it packed itself in
this pane (it keeps the name-to-folder map), so the page never names a path to write into.

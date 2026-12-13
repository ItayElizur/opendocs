# MemoryStore.cs - rationale

## Why a mutex and a temp file
Word, Excel, PowerPoint and Outlook each run in their own process and all use `%LOCALAPPDATA%\OpenDocs\Memory\`. A save is
read-modify-write, so two panes saving at once could lose a line. Each write holds the machine-wide named mutex
`Local\OpenDocsMemory` (per logon session, which is the scope of one user's Office processes), and the new text goes to a
temp file that replaces the old one, so a crash mid-write never leaves half a file. An abandoned mutex (a process died
holding it) is taken over: the files are always whole. Reads take no lock.

## Why forget needs the number and the text
The user can edit the files by hand while a chat is open, which shifts the numbers. `forget_memory` therefore
refuses unless the entry at that number still has the text the model saw, instead of removing a different line.

## Why only bullets are touched
The files are the user's. A line the store did not write (heading, note, a hand-written bullet) is never rewritten:
save appends, forget removes exactly one line, and line endings and the BOM stay as they were. A file that is not
valid UTF-8, cannot be opened, or is over 64 KB is read as far as possible but never written, so nothing the user
wrote is lost to a failed parse.

## Topic names
A topic is only ever the file name `<topic>.md` with `[a-z0-9-]`, 1 to 41 characters, and not a Windows device name.
That cannot hold a separator, `..` or a drive, so no path built from it leaves the memory folder. Saving is limited
to the four fixed topics; reading and forgetting also accept a valid `.md` the user added.

## Why there is no search tool

An earlier version had `search_memory`: split the query into words and return entries containing any of them. It does not work across languages. Hebrew attaches prefixes to words (ה, ב, ל, מ), so a plain substring match misses or over-matches, a stop-word list is per language, and no word match links "boss" to "manager" or Hebrew to English. A memory is at most 200 one-line entries per topic, so the model can do the matching itself, in any language, if it is shown the entries. `read_memory` with no topic therefore returns every topic, newest entries first, within `MaxRecallChars` (8,000, about 2,000 tokens), split evenly between the topics that have entries. A cut topic says how many older entries were left out; `read_memory` with that topic returns the whole file (up to 64 KB). Numbers are the file's own, so `forget_memory` works on what was shown. The cost: up to 8,000 characters of memory text go to the AI provider per recall, which the settings note already says. If memories ever outgrow this, add an embedding or index step then, not before.

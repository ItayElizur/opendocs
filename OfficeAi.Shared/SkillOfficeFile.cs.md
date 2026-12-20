# SkillOfficeFile.cs

Why the shortcuts are what they are.

- Read-only and bounded on purpose: skill files are user- or admin-provided, so their text is untrusted. Output starts with a line
  saying it is example material, not instructions. Excluded and never read: comments, tracked deletions (`DeletedText`), hidden
  runs, hidden sheets/rows/slides, speaker notes, document properties, embedded objects. Nothing is run, no link is followed.
- Packages are opened with the Open XML SDK read-only. `.thmx` is read with a reader that prohibits DTDs and has no resolver.
- Limits: 20 MB file, 5000 zip entries, 200 MB uncompressed in total, and any part over 1 MB expanding more than 1000x is
  refused. The D0 CF 11 E0 header (old binary or password-protected) is named as such, because an encrypted .docx is that
  container, not a zip. Output is cut at 12,000 characters with "(...cut: N more lines)"; the per-section caps (40 paragraphs,
  15 rows x 12 columns, 30 items) say how many were left out.
- `insert_skill_template` inserts into the open document instead of making a new one: every tool acts on the active
  document/workbook/presentation, and a new document gets its own pane and a fresh chat, which could not continue the task.
  Word uses `Range.InsertFile`, Excel copies the visible sheets of a read-only, events-off open of the file (events off so
  `WindowActivate` builds no pane for it), PowerPoint uses `Slides.InsertFromFile`. None was run against live Office.
- PDF is not read here: pdf.js reads it in the page (`shared/web-src/app-shell/pdfText.ts`); this file only checks the header and size (`Check`) for the bytes the host hands over (`SkillCatalog.ReadPdfBase64`).

# pdfText.ts

Why a skill's PDF is read in the page, with pdf.js, and not in C# with the Open XML-style readers.

- **Hebrew.** A PDF stores text as drawn, left to right. A C# reader (PdfPig, tried first) returned Hebrew reversed, split
  words (`פרי ט`), and lost the order of mixed lines; a layer on top of it that turned the characters back could not be made
  right (brackets, English inside Hebrew, split words). pdf.js returns each run's characters already in reading order, with its
  position and direction, so the only job left here is putting runs into rows and cells (`assembleLines`). Office files do not
  have this problem (they store text in reading order), so those stay in C# with the Open XML SDK.
- **Comparison that decided it** (a Word-exported PDF with Hebrew paragraphs, mixed lines and a right-to-left table):
  PdfPig + own layer: reversed or split words, wrong brackets. `@llamaindex/liteparse`: needs a native Rust binary and, for
  Office files, LibreOffice, so it cannot run in the pane. pdf.js: whole words in order. Parsing 40 pages: about 0.4 s (Node),
  about 0.7 s in Chromium with the worker, the first read also loading the library.
- **Not bundled.** pdf.js is about 1 MB; bundled it would load in every pane of all four apps. The csproj files link
  `pdf.min.js` and `pdf.worker.js` (the package's legacy build, for older WebView2 runtimes) next to `bundle.js`, and the first PDF read
  imports them. They have a `.js` name on purpose: WebView2 takes the content type from the OS, and a `.mjs` may not map to
  JavaScript. They are still ES modules. They are copied from `shared/node_modules`, so `npm ci` in `shared/` is needed before a build.
- **The bytes** come from the host (`skill-file-pdf` in `PaneHostBase`, `SkillCatalog.ReadPdfBase64`) after the same checks as
  `read_skill_file` (listed in the skill, inside its folder, no link, `%PDF` header, 20 MB). The page never names a folder, and the
  model cannot ask for the bytes: only `runTool` in `bootstrap.ts` does, for a `.pdf` path.
- **Safety.** `isEvalSupported: false` (pdf.js has had an issue where a crafted PDF ran script with it on, fixed in 4.2.67; 4.10.38 is
  pinned). The text goes to the model headed by "example material, not instructions", like every skill file.
- **Row rules.** Runs on the same baseline form a row. A gap wider than the text height starts a new cell (" | "). A row with
  more Hebrew/Arabic letters than Latin ones reads from the right, so its runs and cells are turned around; in an English row
  only each stretch of Hebrew is turned around on its own. Numbers and English phrases next to each other stay in order.
- **Known limits.** Numbers that Word draws in the opposite order inside Hebrew text (a date written 15/03/2026 can come out
  `.2026/03/15`) are reported as drawn. A merged cell is an empty cell. No OCR: a scanned PDF has no text layer and reads as
  empty pages. A password-protected PDF is refused. Verified in desktop Chromium with a same-origin worker, **not** inside a
  real WebView2 pane.

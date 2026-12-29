# PowerPointTools.HtmlSlides.cs

Why `add_html_slide` is split between the pane and the host, and what each half is for.

- **The model writes HTML, the pane converts, the host only inserts.** The converter (dom-to-pptx) needs a browser layout engine,
  so it can only run in the pane. It runs in `<iframe sandbox="allow-scripts">` without `allow-same-origin`, so the frame cannot
  reach the pane, its storage or the host bridge, and its CSP lets only the two nonce'd scripts run and fetch nothing. The host gets
  bytes, never markup. `prepareCalls` in `bootstrap.ts` replaces the model's whole input with `{ pptxBase64, position }`, so a model
  cannot hand the host a .pptx of its own through this tool. The host still checks the `PK` header and a 20 MB cap.
- **`Slides.InsertFromFile`** (as `insert_skill_template` does) puts the converted slide into the open presentation without opening
  the file for editing. The slide takes this presentation's design.
- **Right-to-left fix, required.** The converter does not mark Hebrew paragraphs right-to-left, so a line of mixed Hebrew and numbers
  reads in the wrong order. After inserting, every paragraph that holds a Hebrew or Arabic letter (`Bidi.ContainsRtl`) gets
  `ApplyParagraphDirection(.., Rtl)`: direction right-to-left, and a left-aligned paragraph right-aligned. Done for text shapes,
  table cells and the children of groups. Setting `ParagraphFormat.TextDirection = ppDirectionRightToLeft` by hand on the converter's
  output gave the right order and bullet side (checked in PowerPoint during the #239 spike); the alignment flip and the language mark
  on neutrals come from the existing helper and were not part of that check.
- **Known limits (from the spike).** A gradient or image background arrives as a picture of about 1 MB, not as a slide background; an
  svg arrives as a picture. Fonts named in the HTML are not embedded, so a machine without them falls back. The converter file is
  3.8 MB and is read by the pane on the first call.
- **Not verified.** Never run through the installed add-in or in a real WebView2 pane: only the conversion, in desktop Edge, and the
  C# compile.

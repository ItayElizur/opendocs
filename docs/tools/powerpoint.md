# PowerPoint tools (`PowerPointAiAddIn/PowerPointTools*.cs`)

Current-state reference for every tool the AI can call in PowerPoint. See
[`docs/architecture.md`](../architecture.md) for the shared editing-mode/transport
architecture.

## Tools (27 total, all genuinely implemented)

The largest tool surface of the four apps. Organized here by area rather than as one
flat table.

**Text direction.** Every text write sets direction per paragraph from `Bidi.DetectDirection` (first letter Hebrew/Arabic,
or a Latin first letter with at least as many Hebrew letters as Latin ones, is right-to-left and right-aligned if it was
left-aligned). Spaces and punctuation of a right-to-left paragraph that need it (`Bidi.RtlSpans`) get the Hebrew
language ID, because left Latin, PowerPoint draws "iPhone הוא" with no space and moves brackets and the final period.
Verified in real PowerPoint (exported slide images) through the add-in's own `SetText`, loaded by reflection, not through the chat panel.

**Reading (4, always allowed, never gated — `READER_TOOLS` in `tools.ts`)**


| Tool | Notes |
|---|---|
| `get_deck_context` | One-line-per-slide outline: slide index + text preview of its shapes. No per-element type/id inventory. |
| `read_slide` | `view:"slide"` (default) — Full text of every shape on one slide, plus its layout, transition, animation count, and speaker notes. Shapes listed back-to-front (z-order). A group is shown as one line with a child count (`view:"group"` expands it). A table is shown as `[table RxC]` plus one `[row] cell | cell | cell` line per row (`OfficeAi.Shared/TableText.cs`, shared with Word): rows and columns are 0-based to match `edit_table` (a person's "row 3" is row 2; the first row is row 0, there is no header row), empty cells stay empty, line breaks collapse to a space, capped at 50 rows / 20 columns with a "+N more" note. PowerPoint answers a merged region's covered positions with the merged cell itself (confirmed live: same text, same `Left`/`Top`), so a position that shares `Left`/`Top` with the one above or to its left is shown as `(merged)` instead of a repeat. `find_text`, `get_deck_context` and group children still use the old flat one-line form. `view:"group"` — Lists a group's children recursively (nested groups expanded in place), each prefixed with a dotted path (e.g. `"3.1.0"`) usable as `shapeIndex` for `set_element_text`/`format_element`. Positional/structural edits still require `group_element` with `action:"ungroup"` first. A shape with several paragraphs is followed by their level, bullet and direction (indexed within the shape, the index `format_element`'s `paragraphIndex` takes). `view:"animations"` — A slide's animations in play order (shape, effect, entrance/exit, trigger, timing) — `animationIndex` in `edit_animation` addresses this same order. `view:"smartart"` — Node text of SmartArt diagrams on a slide; omitting `smartArtIndex` reads every diagram on the slide. |
| `find_text` | Read-only substring/regex search (a regex gets a 2-second limit per piece of text, `SafeRegex`, so a pathological pattern returns an error instead of freezing PowerPoint) across every slide's shape text (text boxes, placeholders, table cells, SmartArt node text) and speaker notes. Returns `[slide i, shape j] text` or `[slide i, notes] text`; a hit in a table cell is `[slide i, shape j, row r, col c] cell text` (0-based like `edit_table`; each table is read once and matched cell by cell, a merged region once). Arguments: `query`, `matchCase`, `max_results`. |
| `list_themes` | Read-only, every mode. Lists the design names in the presentation (`Presentation.Designs`, usable as `apply_theme`'s `designName`), Office's own installed theme names (usable as `officeTheme`; marked "already in the deck" when a design has that name) and a pointer that skill theme files come from the skill tools. `PowerPointTools.File.cs`. **NOT VERIFIED AGAINST LIVE POWERPOINT.** |
| `read_master` | `view:"elements"` (default) — Shapes placed directly on the Slide Master, or one specific layout's own shapes (`layoutName`, substring-matched). `view:"layouts"` — Every layout name in the presentation (across every design/theme), plus how many slides use each — call before passing `layoutName` elsewhere instead of guessing. |

**Slide management**

| Tool | Notes |
|---|---|
| `manage_slide` | `action` is `add` (clone the slide's layout right after it with every text frame cleared), `duplicate` (full copy right after it), `move` (to 0-based `toIndex`), or `delete` (one slide per call; cannot delete the last remaining slide; later slides shift down — re-read before another index-based edit in the same run). |
| `set_slide` | One change per call (giving fields from more than one group errors): `layout` (17 classic `PpSlideLayout` values) or `layoutName` (free text matched against the deck's own theme layouts; give one, not both); `background` (solid color, or `"master"` to drop the slide's own background so the theme's shows again; `slideIndex:-1` applies to every slide, the only change that allows it; `read_slide` says whether a slide follows the master or has its own background); `notes` (replaces the speaker notes); or the entry transition (`effect` — 32 values including `none`, `durationSeconds`, `advanceOnClick`, `advanceAfterSeconds`; the transition fields count as one change, the two advance options are independent toggles and can change without restating `effect`). One edit per call keeps each call one logical change and avoids half-applied slides. |
| `set_headers_footers` | Slide number/footer/date toggles, deck-wide (`slideIndex:-1`) or per-slide — mirrors PowerPoint's native "Insert Header and Footer" dialog. `skipTitleSlide`/`startNumber` are always deck-wide regardless of `slideIndex` (PowerPoint has no per-slide version of either). Arguments: `slideNumberVisible`, `footerVisible`, `footerText`, `dateVisible`, `dateMode` (`auto` or `fixed`), `dateText` (required for `fixed`, and implies `dateMode:"fixed"` when `dateMode` is omitted) and `dateFormat` (one of 7 formats, used only with `dateMode:"auto"`, which must then be passed explicitly; default `M/d/yy`). |

**Shape editing**

| Tool | Notes |
|---|---|
| `set_element_text` | Replaces one shape's text. `bulleted:true/false` controls real PowerPoint bullets — the model is instructed never to type a literal "•"/"-"/"*". `bulletStyle` (`none`/`bullet`/`numbered`, wins over `bulleted`) adds real numbered lists: `numberStyle` (`arabic` 1. / `alphaLower` a. / `alphaUpper` A. / `romanLower` i. / `romanUpper` I., default arabic) and `startAt` (integer >= 1, default 1) are valid only with `numbered` and error otherwise. The style is applied to the whole text range after the text is written, so it covers every paragraph at any nesting level; PowerPoint numbers each level independently and restarts a level's count when the level changes, and `startAt` is applied to the whole range, so it is not a per-level start. Maps to `Bullet.Type = ppBulletNumbered`, `Bullet.Style` (`ppBulletArabicPeriod`, `ppBulletAlphaLCPeriod`, `ppBulletAlphaUCPeriod`, `ppBulletRomanLCPeriod`, `ppBulletRomanUCPeriod`) and `Bullet.StartValue` (member and property names confirmed by reflection against the Office15 PIA, not exercised live). All text writes (and `replace_text`'s `find`) convert `\n`/`\r\n` to `\r`, a real paragraph break; `\v` is kept as a soft line break. In `set_element_text` and the text-box form of `add_shape`, each leading tab, or run of 4 spaces, on a line is one nesting level: the paragraph's `TextRange.IndentLevel` becomes 1 + levels (max 5) and that whitespace is stripped; a remainder of 1-3 spaces stays as text, and text with no whole level is written unchanged. An empty (whitespace-only) line keeps level 1. Table cells, notes, `replace_text`, other shape text and SmartArt do not take levels. Nested bullets verified working in live PowerPoint by the user; the 4-space and whitespace-only paths are covered by unit tests only. The result ends with one line per paragraph range (`DescribeTextParagraphs`, via `ParagraphReport` in OfficeAi.Shared: index within the shape, level, bullet / numbered with its style (`numbered a.`) / no bullet, RTL, alignment, font name/size/bold/italic/underline; Hebrew text reads the complex-script font name) so the model can check what it created. To change only some paragraphs later use `format_element` with `paragraphIndex`. Readback and the paragraph properties it reads checked in a hidden PowerPoint; not exercised through the add-in's own call path. Invalid `bulletStyle`/`numberStyle`/`startAt` are rejected before anything is changed. Numbered lists (`bulletStyle`) are **NOT VERIFIED AGAINST LIVE POWERPOINT** (build + unit tests only). |
| `format_element` | One kind of formatting per call (mixing groups errors): text style (bold/italic/underline/shadow/fontSize/fontName/`color`/alignment/baselineOffset), `fill` (hex or `"none"`), stroke (`strokeColor`/`strokeWidthPt` or `removeStroke`), or `opacity` (via `Fill.Transparency`). The text-style group also takes `level` (1-5) or `delta` (+1/-1) for bullet nesting, `bulleted`, and `bulletStyle`/`numberStyle`/`startAt` (same meaning as in `set_element_text`, so an existing list can be turned into a numbered one, or one paragraph range numbered via `paragraphIndex`, without rewriting the text), and `paragraphIndex` (0-based, optional `endParagraphIndex`) scopes every field of the group to those paragraphs (`TextRange.Paragraphs(i, n)`) instead of the whole text; `fontName` also sets `NameComplexScript` when the text contains Hebrew or Arabic (`Bidi.ContainsRtl`), because `Font.Name` alone is only the Latin font and Hebrew is drawn with the complex-script font; Latin-only text keeps its complex-script font, so a Latin display font such as Impact is not pushed onto text it has no letters for (checked by reading the properties, rendering not seen). The result ends with the same per-paragraph lines as `set_element_text`. **Strikethrough deliberately not implemented** — this PIA has no `TextFrame2` member on `Shape` at all (confirmed via a `CS0234` compile failure), unlike Excel's newer text model. |
| `set_element_transform` | One of: left/top/width/height/rotation, or `order` (z-order: `bringToFront`/`sendToBack`/`bringForward`/`sendBackward`). Changing the order shifts other shapes' `shapeIndex` on the slide — re-read before addressing another shape by index in the same run. Top-level shapes only. |
| `delete_element` | Deletes one shape. |
| `edit_picture` | `kind:"add"` — inserts a picture on a slide from a **full local drive path only** (`PathGuard`, same rule as the other image paths); natural size shrunk to fit the slide, or proportional from one of `width`/`height`, or stretched to both; omitted `left`/`top` centers that axis; returns the new `shapeIndex`; the shape is deleted again if placing it fails. Both `crop` and `replace` work only on a picture (plain or linked); anything else errors with "is not a picture" and changes nothing. `crop` also accepts a placeholder that holds a picture; `replace` refuses any placeholder, because replacing deletes the old shape and PowerPoint recreates an empty placeholder (seen live on a title: its text was lost). `kind:"crop"` — Fractional crop (0..1) against current on-slide size. Documented imprecision under repeated crops. `kind:"replace"` — **Full local drive path only** (`PathGuard`, same rule as Excel/Word; also `edit_master_element` icons) — swaps a picture's content in place, keeping position/size/rotation/approximate z-order. `localPath` is the full local drive path for `add` and `replace`; `keepCrop` applies to `replace` only. |

**Shape creation, copy/move, and grouping**

| Tool | Notes |
|---|---|
| `add_shape` | 26 presets + textbox, shares Excel's ported `ShapeTypeMap`; unrecognized name errors listing valid ones (no longer a silent rectangle fallback). **No `shapeType` makes a text box** (`text` required; `bulleted:true` for a real bulleted list, `bulletStyle:"numbered"` plus `numberStyle`/`startAt` for a numbered one, same as `set_element_text`). No fill/line params — chain `format_element`. |
| `copy_element` | No `targetSlideIndex` (or the same slide): copies a shape on the **same** slide with the native `Shape.Duplicate` — every shape kind, including groups/pictures/tables/charts/SmartArt; offset or exact position; auto-deduped name. A `targetSlideIndex` on a **different** slide: copies it there using PowerPoint's own native copy/paste (the real Windows clipboard — an explicit exception to this codebase's usual rule against it, since it reproduces the exact underlying OOXML the same way Ctrl+C/Ctrl+V does), every shape kind with full native fidelity. `move:true` (different slide only) also removes the original — atomic (only removed once the copy fully succeeds). `offsetX`/`offsetY` (points, default 12) apply to same-slide copies only and are ignored when `left`/`top` is given. |
| `copy_element_style` | Format painter: native `Shape.PickUp`/`Apply` (not the clipboard) for broad fidelity (fill/outline/shadow/3-D/bevel), plus targeted per-run text formatting, text outline/strikethrough/glow/reflection, text-box anchor/margins, gradient/patterned fill, dash/arrowhead outlines, rotation, flip, and AutoShape adjustment handles. Not position or size. Targets can span any slide. `targets` is an array of `{slideIndex, shapeIndex}` shapes to copy the formatting to. |
| `group_element` | `action:"group"` groups two or more top-level shapes (`shapeIndexes`); `action:"ungroup"` promotes a group's children back to top-level (`shapeIndex`). Both shift other shapes' indices on the slide — re-read before another index-addressed edit in the same run. |

**Tables**

| Tool | Notes |
|---|---|
| `edit_table` | `kind` selects the operation: `create` (native `Shapes.AddTable`, optional pre-filled `cells`, `left`/`top`/`width`/`height` default 100/100/400/200), `set_cell` (replaces one cell's text), `insert-row`/`delete-row`/`insert-col`/`delete-col` (bounds-checked — an out-of-range `index` errors with the valid range rather than a raw COM error; inserts also accept `index` == count to append after the last row/column; shifts later indices), or `style` (firstRow/bandRow, shading, `borderPreset`: `all` (every cell edge) / `outline` (outer perimeter only) / `none`). Row/col index 0 is just the first physical row/column, including a header row — there's no separate header concept in the index space. `create` takes `rows` and `cols`; `set_cell` takes the cell text as `paragraphs`; `style` also takes `shadingColor`, `borderColor` and `borderWidthPt`. |

**Charts**

| Tool | Notes |
|---|---|
| `edit_chart` | `kind:"create"`: column/columnStacked/bar/barStacked/line/area/pie/doughnut/scatter/radar/bubble (`chartType`; for scatter the categories are the X values, written as numbers when they look like numbers; for bubble the first series is Y and the second the bubble size; enum'd from the corrected chart-type map), writes real data into the chart's embedded Excel workbook; a series/categories length mismatch errors instead of drawing a silently wrong chart; position/size default 100/100/400/300. `kind:"update"`: `chartType`, `title`, `legendPos` (`none`/`right`/`top`/`left`/`bottom` + short aliases `r`/`t`/`l`/`b`), `dataLabels` (`none`/`value`/`percent`), `gridlines` (errors with a clear message on chart types with no value axis, e.g. pie/doughnut); exactly one property per update call (more than one errors), so a call is one edit and one undo step. |

**SmartArt**

| Tool | Notes |
|---|---|
| `edit_smartart` | `kind`: `create` (7 layout keys list/process/cycle/hierarchy/pyramid/matrix/venn mapped to native SmartArt layouts by display name; flat `items` list only; unrecognized key errors listing the 7 valid ones; a valid key with no matching gallery layout gives a distinct error), `set_text`, `add_node`, `delete_node`, `set_style` (colorName/quickStyleName, substring-matched against the gallery), `set_layout`, `set_direction` (`reverse:true` flows the diagram right-to-left, `false` restores left-to-right; fails if the layout cannot reverse). Node text that is mostly right-to-left gets right-to-left paragraph direction (direction only, not alignment); clearly left-to-right text resets a node that is currently right-to-left. `smartArtIndex` is 0-based **within that slide** and is not used by `create`. `delete_node` shifts later indices. `nodeIndex` (0-based) is required for `set_text` and `delete_node`. |

**Animations & transitions** — see also `set_slide` above

| Tool | Notes |
|---|---|
| `edit_animation` | `kind`: `add` (entrance by default or `exit:true`, 20 effect names, `trigger` (`onClick`/`withPrevious`/`afterPrevious`), duration/delay; no directional variants, e.g. "wipe from the left" — base effect only; returns the new `animationIndex`), `delete`, `set_timing` (duration/delay/trigger), `reorder` (`toIndex`). `animationIndex` addresses current play order (call `read_slide (view=animations)` first); delete/reorder shift later indices. `delaySeconds` sets the delay. |

**Slide Master**

| Tool | Notes |
|---|---|
| `edit_master_element` | `kind:"add"` (`contentType` `icon` or `text`) — Pins a persistent icon or text label to the Slide Master (shows on every slide) or one specific layout (`layoutName`). Corner placement (inset by `marginPt`) or exact `left`+`top`. Known limits: only the default (first) Slide Master is reachable without `layoutName`; a layout with "Hide Background Graphics" won't show a master-level element. `kind:"move"` — Moves/resizes/rotates an existing master element by `masterShapeIndex` (from `read_master`) — works on theme placeholders too. `kind:"remove"` — Deletes a master shape by index. Refuses to delete a theme placeholder (marked `(placeholder)` in `read_master`) — use `set_headers_footers`'s `*Visible:false` to turn one off instead. `add` takes `corner` (`topLeft`, `topRight`, `bottomLeft` or `bottomRight`; required unless `left`+`top` are both given) and, for an `icon`, `localPath` (a local image file). |

**Search/replace across the deck**

| Tool | Notes |
|---|---|
| `replace_text` | Every text-frame shape (text boxes, title/body placeholders) on every slide, plus speaker notes unless `includeNotes:false`. **Not** table cells or SmartArt node text — use `edit_table`/`edit_smartart`. `regex:true` supports `$1`-style backreferences. Reports the number of occurrences actually replaced. `matchCase` makes the match case-sensitive. |

**Undo/redo (2)**

| Tool | Notes |
|---|---|
| `undo_last_action` / `redo_last_action` | PowerPoint's own Ctrl+Z/Ctrl+Y. PowerPoint's object model has no Undo/Redo method, so these go through the generic ribbon-command dispatch, `Application.CommandBars.ExecuteMso("Undo"/"Redo")`, with a `GetEnabledMso` pre-check so an empty stack reports "Nothing to undo/redo" instead of a silent no-op (`PowerPointTools.History.cs`). `Application.StartNewUndoEntry()` runs before **every** non-read tool call — undo/redo included, an intentional difference from Word, whose `UndoRecord` wrapping excludes them — so one tool call = one undo step. Track Changes mode and up. |

**File (1)**

| Tool | Notes |
|---|---|
| `save` | Saves the open file in place, or opens the Save As file dialog (`Application.FileDialog[msoFileDialogSaveAs]` — PowerPoint has no `Dialogs` collection; `Show()` picks the target, `Execute()` saves) when `saveAs` is true (default false) or the file has never been saved. `saveAs` must be true whenever the user wants a copy, a new name, another location or another format. A cancelled dialog returns a non-error "cancelled" result with `Mutated: false`; the dialog is modal on PowerPoint's UI thread and Stop cannot dismiss it (`PowerPointTools.File.cs`). **NOT VERIFIED AGAINST LIVE POWERPOINT** — compiles clean in Debug and Release, dialog members confirmed by reflection against the PIA, never exercised against a running instance. Track Changes mode and up. |
| `insert_skill_template` | `skill`, `path` (a `.pptx` in a skill), optional `position` (slide number to insert after; default the end, 0 = first). Inserts all of the template's slides into the OPEN presentation with `Slides.InsertFromFile` (the file is never opened for editing; a new presentation would get its own pane and chat). The slides take this presentation's design, so the template's own theme is not carried over; hidden slides are inserted too. The result tells the model the content is example material (keep layout, replace facts, names and figures). `PowerPointTools.File.cs`, shared tool in `sharedTools.ts`. **NOT VERIFIED AGAINST LIVE POWERPOINT** — compiles clean in Debug against the PIA (so the call signatures exist), never exercised against a running instance. Track Changes mode and up. |
| `apply_theme` | Restyles the deck, or only the slides in `slides` (1-based numbers; omitted or empty = all; whole numbers in range with no duplicates, else a clean error; parsed by `SlideSelection`). With none of the three it is an error that tells the model to call `list_themes`. Give exactly one of `designName`, `officeTheme` or `skill`+`path` (more than one is an error). `followMasterBackground` (boolean, default true): the restyled slides that have their own background (set earlier with `set_slide` background) are set back to follow the master so the theme's background shows, and the result names them; `false` leaves their own backgrounds, and the result says the theme's is not visible there. Text colors and fonts set directly on shapes are never touched. The tool description and prompt tell the model to read the slides first and, when one has its own background (`read_slide` says so), ask the user before letting the theme replace it, and never to rewrite slide text for a theme request. `officeTheme` is the exact name (case-insensitive, no path characters; `OfficeThemes`) of a `.thmx` in Office's own theme folders, top level only, in order: `<Application.Path>\..\Document Themes 16`, `<Application.Path>\Document Themes 16`, `%APPDATA%\Microsoft\Templates\Document Themes`; no fuzzy match ("Burn" does not find "Film Burn"; the model is told to offer the listed names). It then takes the same route as a skill file (whole deck: `ApplyTheme`; subset: `Designs.Load`) after `SkillOfficeFile.Check`. On the dev machine the install holds, for example, Film Burn, Office Theme, Retrospect, Slice, Wisp, Facet, Ion, Integral, Gallery, Organic and the `-new` variants of Archway, Dune, Helena and others. `designName` (a design already in the deck: each chosen slide is moved to that design's layout of the same name; a slide with no match is left alone) or `skill` + `path` (same `SkillCatalog.ResolveFile` and `SkillOfficeFile.Check` checks as `insert_skill_template`, no arbitrary paths; extension rule `SkillOfficeFile.IsThemeFile`: `.thmx`, `.potx`, `.pptx`). Whole deck from a file: `.thmx` through `Presentation.ApplyTheme`, `.potx`/`.pptx` through `Presentation.ApplyTemplate` (replaces the master and layouts, so `edit_master_element` shapes and custom layouts may be lost). A SUBSET from a file: the file is loaded with `Designs.Load` as an extra design (first reusing a design in the deck named like the file, so repeated subset applies do not add copies; NOT VERIFIED that a loaded design takes the file name; the result says when a design was added even if no slide moved) and the chosen slides are moved to its same-named layouts (chosen over `Slide.ApplyTemplate`, which is also in the PIA, because it may add a design per call; the loaded design stays in the deck). The result lists the slides restyled and those left alone. `PowerPointTools.File.cs`. Track Changes mode and up. **Undo:** no snapshot is taken. Every tool call starts its own undo entry (`StartNewUndoEntry`), so `undo_last_action` (the ribbon Undo, the same command as Ctrl+Z) is the way back, and the result says so; whether `ApplyTheme`/`ApplyTemplate` register as a single undo entry is NOT VERIFIED. A snapshot (`Design.SaveTemplate` to a temp `.thmx`, or remembering each slide's layout) was rejected: it cannot restore custom layouts, master elements or per-slide overrides, so a half-faithful 'undo' would be worse than none. **NOT VERIFIED AGAINST LIVE POWERPOINT** (including `Designs.Load` of a theme file, whether slides keep layouts of the same name after `ApplyTheme`, and what happens to custom layouts and `edit_master_element` shapes: the result text warns they may be lost) — compiles clean in Debug against the PIA; reflection confirms `_Presentation.ApplyTheme(String)`, `ApplyTemplate(String)` and a writable `Slide.CustomLayout`. |
| `search_contacts` | Looks up people in Exchange (personal Contacts, then the Global Address List) by name or email fragment, with the same output as Outlook's tool. Windows Integrated Auth as the signed-in user, on-prem Exchange only; the address used for Autodiscover comes from the user's AD entry. It runs in the pane host off the UI thread, not through `Execute()`. Available in every editing mode (read-only tool). **NOT VERIFIED AGAINST LIVE EXCHANGE** — build clean only. |

## Missing entirely (confirmed absent from both the C# switch and the advertised tool list)

- `execute_slide_script` — no scripting DSL; every multi-property/multi-element edit
  must go tool-by-tool, rather than as one atomic batch script.
  This remains a real gap today.
- The entire deck-generation pipeline: `ask_clarification`, `plan_deck`,
  `generate_deck`, `regenerate_slide`, `save_style_template`, `list_style_templates`.
- No automatic post-edit audit/QC pass (geometric overflow/overlap/bounds check, or a
  vision-based review of generated slides); nothing here checks the result of an edit
  automatically.
- No `add_comment`-equivalent for PowerPoint (unlike Word), so Comment Only mode
  currently behaves identically to Read Only.

## Structural fragility note

Shapes are addressed by **positional index** (`slideIndex`, `shapeIndex` into
`slide.Shapes`, or a dotted path like `"3.1.0"` for a shape inside a group) rather than
a stable id — indices shift whenever shapes are added/removed/reordered/grouped, Several tools' descriptions explicitly tell the
model to re-read the slide after a structural change, but there's no protection against
acting on a stale index otherwise.

## Skill tools (shared by every app)

Offered only when this app has at least one skill, in every editing mode (both only read). See
`docs/architecture.md`, "Skills".

| Tool | Notes |
|---|---|
| `load_skill` | Returns a skill's instructions, starting with `Base directory for this skill: <dir>` and ending with the skill's file list. Answered by the panel from the catalog the host injected; refuses a skill marked `disable-model-invocation`. Never reaches the add-in. |
| `read_skill_file` | Returns one file from that list as text (at most 256 KB), or, for a binary file, its full path for a tool that takes a file path. Answered once for every app in `PaneHostBase`; only files found when the skill folder was scanned, never through a link (`OfficeAi.Shared/SkillCatalog.cs.md`). **NOT VERIFIED AGAINST LIVE OFFICE**: unit-tested and built clean in Debug and Release, never called from a running pane. |

## `save_skill` (shared)

Offered only when the app has a skill named `create-skill` (it ships in the package), from Track Changes up; the shipped `policy.json` makes the user Approve each save (its `*` rule) except in Full autonomy; not a COM tool: `PaneHostBase.SaveSkill` and `SkillSave.Save` write the user's own skills folder. `includeOpenDocument` stores a copy of the open document under `templates/` with `Presentation.SaveCopyAs` (at most 256 KB). Details: `docs/architecture.md`, "Creating and improving skills". **NOT VERIFIED AGAINST LIVE POWERPOINT** inside the add-in; the copy call was run in a separate instance.

# Excel tools (`ExcelAiAddIn/ExcelTools*.cs`)

Current-state reference for every tool the AI can call in Excel. See
[`docs/architecture.md`](../architecture.md) for the shared editing-mode/transport
architecture.

## Top-level tools (13)

10 read/query tools plus `propose_operations`, `save` and `insert_skill_template`. The read side is
(`get_workbook_context`, `read_range`, `read_cells`,
`select_range`, `read_formats`, `read_sheet_features`, `read_chart`, `find_cells`, `trace_precedents`,
`trace_dependents`). `get_workbook_context` reports a selected chart, picture or shape by kind and name (`Selection: chart "Chart 1" (an object, not cells)`); it used to fail with a COM cast error whenever one was selected. `read_sheet_features` lists every chart and other shape by name, kind and anchor cell, and each conditional format rule (range, type, operator, formulas, fill and font colour; color scales, data bars and top/bottom rules are only named). `read_chart` takes `chartPath` (optional when the sheet has one chart) and `sheet`, and reports one chart in the words `edit_chart` takes: type, title, legend, position and size, style and palette, each series (name, source formula, colour or line, own type, secondary axis, labels, trendlines), per-slice colours of a pie or doughnut, and each axis (title, gridlines, scale, number format). It is read-only, in both tier lists (`ExcelTools.cs` `AlwaysAllowedTools`, `tools.ts` `READ_ONLY_TOOL_NAMES`) (`ExcelTools.ChartRead.cs`). `read_range`, `select_range`, `read_formats`, `trace_precedents` and `trace_dependents` take `sheet` and `address`; `read_range` (2000-cell cap) and `read_cells` (taking `sheet` and `addresses`, an array) format date cells detected via `Range.get_Value()` in ISO 8601 (`yyyy-MM-dd`, `yyyy-MM-ddTHH:mm:ss` when not midnight, or `HH:mm:ss` for a time-of-day cell, `36:00:00` for a duration) while keeping `Value2` for numbers, currency and text. Excel returns time and duration cells as plain doubles, so they are recognised from the cell's number format (`ExcelCellValue.IsTimeFormat`, read once per column) (`OfficeAi.Shared/ExcelCellValue.cs`; dates, times and the format lookup checked in real Excel through COM, **not through the add-in's tool call**). An error cell still reads as its number (`-2146826246` for `#N/A`). `read_formats` (200-cell cap) reports, per explicitly-formatted cell, font style, number format, alignment, `fillColor` (hex or `none`, with the pattern and its colour for a hatch or gradient), `fontColor` (hex) and per-edge `borders` (left/top/bottom/right as style/weight/colour, plus diagonals); cells with identical formatting are grouped (`A1, B1: ...`), a merged area is reported once, from its top-left cell, and a cell whose only formatting is a fill or non-black font colour is included. Its tool description tells the model to read formats before describing or copying a cell's look. Theme colours are read through the resolved RGB (`Interior.Color`/`Font.Color`); `ThemeColor` and `TintAndShade` are not reported.
`find_cells` takes `query`, `regex`, `look_in`, `sheetId`, `allSheets`,
`errors_only` and `max_results`. There is no `load_guide` tool (deliberately out of scope — not needed at the
current number of operations).

`save` (`ExcelTools.File.cs`) saves the workbook in place, or opens the modal Save As dialog (`Application.Dialogs[xlDialogSaveAs]`, after resetting a pointer the chat pane may have left hidden) when `saveAs` is true (default false — must be true whenever the user wants a copy, a new name, another location or another format) or the workbook has never been saved. A cancelled dialog returns a non-error "cancelled" result with `Mutated: false`. Track Changes mode and up. **NOT VERIFIED AGAINST LIVE EXCEL** — compiles clean in Debug and Release and it builds against the PIA and the earlier GetSaveAsFilename-based version was exercised by hand, but this exact dialog + pointer-reset combination has not been confirmed in a running instance.

`insert_skill_template` (`ExcelTools.File.cs`, shared tool in `sharedTools.ts`) takes `skill` and `path` (a `.xlsx` in a skill) and copies the template's visible sheets, in ONE `Sheets.Copy` call so formulas between them stay inside the copy, after the last sheet of the OPEN workbook (a name already in use gets a number added). Tools act on the active workbook, so a new workbook would get its own pane and chat. The skill file is opened read-only with `EnableEvents` off (so no pane is built for it), never edited, and closed again; hidden sheets are not copied. The result tells the model the content is example material (keep layout, replace facts, names and figures). **NOT VERIFIED AGAINST LIVE EXCEL** — compiles clean in Debug against the PIA (so the call signatures exist), never exercised against a running instance. Track Changes mode and up.

`search_contacts` (shared, `OfficeAi.Shared/ExchangeContacts.cs`) looks up people in Exchange (personal Contacts, then the Global Address List) by name or email fragment, with the same output as Outlook's tool. Windows Integrated Auth as the signed-in user, on-prem Exchange only; the address used for Autodiscover comes from the user's AD entry. It runs in the pane host off the UI thread, not through `Execute()`. Available in every editing mode (read-only tool). **NOT VERIFIED AGAINST LIVE EXCHANGE** — build clean only.

`find_cells` and `propose_operations`' `find_replace` op both default to **the active
sheet only** (matching Ctrl+F/Ctrl+H's default "Within: Sheet"), with an `allSheets`
boolean to search the whole workbook ("Within: Workbook") or `sheetId` to name one
specific sheet. Both use Excel's native `Range.Find`/`FindNext` for the plain-substring
path (one native pass per `LookIn` mode, not a per-cell `foreach` scan) — `regex:true`
still needs a per-cell scan, since Excel's `Find` has no regex mode (and every pattern gets a 2-second limit per cell through `SafeRegex`, so a pathological one returns an error instead of freezing Excel). `find_replace`
only ever touches literal cell **values**, never formulas — use `find_cells` to locate
formulas, then `set_formula` to edit them.

No `undo_last_action`/`redo_last_action` for Excel. An earlier version dispatched
`Application.CommandBars.ExecuteMso("Undo"/"Redo")`, but that can't work for the
assistant's own edits: every write this add-in makes goes through the object model
(`propose_operations`, find/replace, etc.), and Excel clears its whole undo stack on
any object-model write — so right after an AI edit there is nothing to undo, and the
tool would later undo the *user's* next manual edit instead. `Application.OnUndo` only
takes a VBA macro name, so it isn't usable from a C# add-in. A snapshot-based custom
undo (the approach Outlook's undo/redo uses) was considered and not pursued; the tools
were removed rather than ship something misleading.

Notable native-COM advantage: `find_cells`'s `errors_only` mode uses
`Range.SpecialCells(xlCellTypeFormulas, xlErrors)` — a genuinely native error-cell
scan, the categorical VSTO/COM advantage over Office.js's wildcard-only `Range.find`.

## `propose_operations` operation kinds (54)

When the policy asks for approval, each operation of a call gets its own card (`web-src/confirm.ts`), one after another: kind, sheet and address/range (or row/column number and count, or source and target for copy/move) and a short preview of the new value. Declining one leaves the others, and the model is told what was declined. Unproven against live Excel.

Column arguments (`startCol` of `insert_cols`/`delete_cols`, `column` of `set_col_width`/`set_cols_hidden`) take a number or column letters (`"D"`), converted by `TextUtil.ColumnNumber`. `format_range` clears a fill with `fillColor: "none"` (or `null`) and resets the font colour with `fontColor: "auto"` (or `null`). Unproven against live Excel.

| Group | Kinds |
|---|---|
| Writing | `set_cell`, `set_formula`, `set_range`, `clear_cell`, `clear_range`, `find_replace` |
| Formatting | `format_range` |
| Layout | `sort_range`, `merge_cells`, `unmerge_cells`, `copy_range`, `move_range`, `set_row_height`, `set_col_width`, `set_rows_hidden`, `set_cols_hidden`, `set_freeze`, `set_page_setup` |
| Structure | `insert_rows`, `delete_rows`, `insert_cols`, `delete_cols`, `add_sheet`, `delete_sheet`, `duplicate_sheet`, `set_sheet_hidden`, `move_sheet`, `protect_sheet`, `rename_sheet` |
| Charts/visuals | `add_chart`, `edit_chart`, `delete_visual`, `add_sparkline`, `add_shape`, `edit_shape`, `add_image` |
| Tables | `add_table`, `add_table_row`, `add_table_column`, `delete_table_row`, `delete_table_column`, `delete_table` |
| Pivot | `add_pivot`, `refresh_pivot` |
| Data | `set_hyperlink`, `set_note`, `add_defined_name`, `delete_defined_name`, `set_filter`, `clear_filter`, `set_filter_criteria`, `add_conditional_format`, `clear_conditional_formats`, `set_data_validation` |

`copy_range`/`move_range` duplicate or relocate an arbitrary
rectangular range (capped at 2000 source cells; floating objects inside the range are
not moved; `move_range` clears the source as part of the move, native Excel Cut
behavior, and other formulas referencing the moved cells auto-update).

Every kind's real per-field JSON Schema lives in `EXCEL_OPS` (`ExcelAiAddIn/web-src/
tools.ts`) — the single source of truth for both the wire schema and the human-readable
description, cross-checked exhaustively against `ExcelTools.cs`'s `ProposeOperations`
switch.

Known limitations:

| Op | Gap |
|---|---|
| `add_image` | **Full local drive paths only** (`PathGuard`) — remote URLs, network (UNC) and relative paths are refused ("air-gapped deployment"; a network path would make Windows send the login hash to that server). Deliberate scope boundary, not a bug. |
| `add_shape` | 26 named preset types + textbox (case-insensitive match, unknown name errors listing valid ones) — not the full OOXML preset-geometry set. |
| `set_data_validation` | `checkbox` kind explicitly rejected — Excel's Data Validation COM API (verified via reflection against the referenced PIA) has no boolean-checkbox validation type; only 5 kinds exist total (`list`/`listRef`/`numberBetween`/`dateBetween`/`formula`), none map to it. |

`format_range` and `add_chart` are fully covered: `format_range`
covers font name/size/color, strikethrough, underline (enum-or-boolean),
horizontal/vertical alignment, wrap, rotation, indent, and full border control
(preset+edges+style+color); `add_chart` shares the same chart-type vocabulary as
`edit_chart` (column/columnStacked/bar/barStacked/line/area/pie/doughnut, `scatter`, `radar` and `bubble`: the shared `ChartTypes.ByName`; scatter needs numbers in the first column, bubble three columns X, Y and size) and supports
rebinding to a new range (`dataRange`+`dataSheet`+`plotBy`).

`add_chart` gets the same check with its own short list (`dataRange`, `categoryRange`, `chartType`, `title`, `name`): a property it does not take, such as `legend`, fails and points to `edit_chart`, where it used to be skipped with an "ok". A chart sheet (a chart on its own sheet, no cells) no longer breaks the tools: `get_workbook_context` reports it as the active sheet, and a tool that needs cells and gets a chart sheet (no `sheet` given, or a `sheet`/`sheetId` that names one) answers that it is a chart sheet instead of a COM cast error. `edit_chart` checks its arguments before it touches the chart (`OfficeAi.Shared/ChartEditArgs.cs`, unit tested): a property it does not have, a value of the wrong type or outside its list fails with a message naming the fix. Before this, `legend` given as an object and `seriesColors` given as a list were skipped and the call still said it worked. A legend title is refused outright: Excel's legend has no title. Beyond type, title, legend, data labels, `seriesColors` and `seriesData`, it sets (each property verified through COM in a real Excel, `ExcelTools.ChartStyle.cs`):

| Group | Properties |
|---|---|
| Style | `chartStyle`, `chartColor` (a palette name: `colorful1`-`colorful4`, `accent1`-`accent6` (shades of one theme accent colour), `grey`; the older numbers 1-26 still work) (applied first, they reset earlier colours and fonts), `titleStyle` {size, bold, color}, `chartArea` {fill, border}, `plotArea` {fill} (`"none"` removes) |
| Elements | `axisTitles` {category, value}, `gridlines` {major, minor}, `dataTable`, `dataLabelPosition` |
| Axes | `valueAxis` {min, max, majorUnit, auto (which of those go back to automatic), numberFormat, log}, `categoryAxis` {reverse}; a pie or doughnut has no axes: axis properties on one fail before anything is changed |
| Series | `seriesOptions` [{index, chartType (combo), secondaryAxis, lineColor, lineWeight, marker, markerSize, smooth, trendline}], `addSeries` [{name, values, categories, sheet}] (a new series takes the first series' category labels unless `categories` is given), `gapWidth`, `overlap` |
| Pie | `pointColors` (one hex per slice of the first series), `explode` {point, percent}, `firstSliceAngle` |
| The chart object | `anchorCell`, `width`, `height`, `placement` |

When Excel refuses a value it would not take for this chart type (a label position that does not fit, a style number it does not have), the error names the property and says that the ones before it in the call were applied. `read_chart` lists at most 30 slices of a pie or doughnut and counts the rest. Not supported: legend title, error bars (not confirmed to work).

No `dataSource`/provenance-enforcement mechanism exists anywhere (see
[`docs/architecture.md`](../architecture.md) — nothing analogous exists in
OpenDocs's Excel or PowerPoint chart tools).

## Skill tools (shared by every app)

Offered only when this app has at least one skill, in every editing mode (both only read). See
`docs/architecture.md`, "Skills".

| Tool | Notes |
|---|---|
| `load_skill` | Returns a skill's instructions, starting with `Base directory for this skill: <dir>` and ending with the skill's file list. Answered by the panel from the catalog the host injected; refuses a skill marked `disable-model-invocation`. Never reaches the add-in. |
| `read_skill_file` | Returns one file from that list as text (at most 256 KB). A `.docx`, `.xlsx`, `.pptx`, `.thmx` or `.pdf` (up to 20 MB; a PDF is read in the pane by pdf.js: text only, first 40 pages, Hebrew and Arabic in reading order, table cells split by " | ", no layout or scanned text) comes back as a description of its structure and example content instead (`OfficeAi.Shared/SkillOfficeFile.cs`, at most 12,000 characters; Word: page setup, styles, headings, first paragraphs, tables, headers/footers; Excel: visible sheets, first 15 rows x 12 columns with formulas, tables, charts, names; PowerPoint: visible slides, layouts, theme; theme: colors, fonts, format scheme). Comments, tracked deletions, hidden text/sheets/slides, speaker notes and document properties are never read. Missing, empty, oversize, corrupt, encrypted/old-format, zip-bomb-shaped and macro-enabled (`.docm`, `.xlsm`, `.pptm`, ...) files give an explicit error. Any other binary file returns its full path for a tool that takes a file path. Answered once for every app in `PaneHostBase`; only files found when the skill folder was scanned, never through a link (`OfficeAi.Shared/SkillCatalog.cs.md`). **NOT VERIFIED AGAINST LIVE OFFICE**: unit-tested and built clean in Debug and Release, never called from a running pane. |

## `save_skill` (shared)

Offered only when the app has a skill named `create-skill` (it ships in the package), from Track Changes up; the shipped `policy.json` makes the user Approve each save (its `*` rule) except in Full autonomy; not a COM tool: `PaneHostBase.SaveSkill` and `SkillSave.Save` write the user's own skills folder. `includeOpenDocument` stores a copy of the open document under `templates/` with `Workbook.SaveCopyAs` (at most 256 KB); the copy is scanned first and, if it holds comments, tracked changes, hidden content or speaker notes, the call is refused once with the list until repeated with `confirmedDocumentContents` true (`SkillDocumentScan`, unit-tested, not run against a real Office-saved copy). Details: `docs/architecture.md`, "Creating and improving skills". **NOT VERIFIED AGAINST LIVE EXCEL** inside the add-in; the copy call was run in a separate instance.

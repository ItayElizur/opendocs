# ExcelTools.Read.cs

## `ReadRange` and `ReadCells` - `Value2` + `get_Value()`

`Range.Value2` returns dates as bare OLE Automation serial numbers (e.g. `46446` for `2027-02-28`), which models frequently misconvert. Reading `Range.get_Value(Type.Missing)` alongside `Range.Value2` lets us detect date/time cells (`typed is DateTime`) in one extra bulk COM call per range instead of a per-cell `NumberFormat` loop (critical at the 2000-cell cap), while keeping `Value2` for every non-date cell so currency cells keep their full-precision `double` instead of `VT_CY` `decimal` rounded to 4 decimals.

When `get_Value()` returns a `DateTime` whose date part is `1899-12-30` (the OLE Automation day-0 epoch for serials in `[0, 1)`), `ExcelCellValue` emits only `HH:mm:ss` so time-only cells do not show an `1899` date.

Checked in real Excel (16.0): a time-of-day or duration cell (`hh:mm`, `h:mm AM/PM`, `[h]:mm:ss`) does **not** come back from `get_Value()` as a `DateTime`; it is a plain double, so the branch above never fires for it. `ExcelCellValue.IsTimeFormat` therefore reads the cell's `NumberFormat` (a COM call, made only for doubles: once for the whole range when the format is uniform, otherwise once per column, and per cell only inside a column that is itself mixed, up to 500 cells) and prints such a double as `HH:mm:ss` (`36:00:00` for a 1.5-day duration). A `DateTime` is rounded to the second before the midnight test, so a value a millisecond short of midnight reads as the next day. Errors (`#N/A`) still come back as their number (`-2146826246`).

## `ReadFormats` - 200-cell cap

PP-13 Task 3: measured ~1.1s for a 200-cell read with the widened
per-cell property set (12 COM reads/cell vs. the previous 4) on this
dev machine - comfortably under the ~2s budget the plan flagged, so
the 200-cell cap is kept as-is rather than lowered or split into a
properties?:string[] filter.

Issue #202 added Interior.Pattern, Interior.Color, Font.Color and per-edge Border LineStyle/Weight/Color
(up to 4 more COM reads per bordered edge). The ~1.1s figure above predates that and was NOT re-measured
(no live Excel); the cap is unchanged.

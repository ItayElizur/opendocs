# ExcelTools.ChartRead.cs

`read_chart` (#128) reports one chart in the vocabulary `edit_chart` takes, and `AppendVisuals` lists each chart and other shape in `read_sheet_features`, so the model can find a chart's name and read it before changing it (before this it could not read a chart at all).

- Every property is read through `Try`: a pie has no axes, a line series has no fill, and Excel answers those with a bare HRESULT. A property that is not there is left out, not turned into an error.
- Chart-level type names come from `ChartTypes.ByName`; Excel also reports `-4111` (combination, once a series has its own type) and 63-66 (line with markers, once markers are set), which are named here.
- A slice's colour costs three COM objects (a Point, its Interior, the colour) and a pie has one per category, so at most 30 slices are read and the rest are counted ("N more slices not read"). Measured: a 1000-slice pie reads in about 0.4 s; the unbounded loop was several seconds. Slices that were never changed by hand have the palette's colours anyway. This is pie-specific because other chart types report one colour per series.
- A series drawn as a line shows its line colour and weight; others show their fill. A pie shows `slice colors (pointColors)` in the order `pointColors` takes.
- With one chart on the sheet `chartPath` can be left out; with several, the call fails and lists their names.
- Read-only: in `AlwaysAllowedTools` and `READ_ONLY_TOOL_NAMES`, which `TierListsAgreeTests` keeps equal.

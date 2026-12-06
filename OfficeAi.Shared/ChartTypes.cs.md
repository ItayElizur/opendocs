## ChartTypes

```
/// Chart-type name to Office's xlChartType code, shared by Word, Excel and
/// PowerPoint. All three drive the same Office charting engine and so use
/// the same numeric codes.
///
/// Previously three separate copies, one per app - a duplication that had
/// already caused one shipped bug and one capability gap:
///   - PptChartTypeMap's "bar" was independently wrong (51/xlColumnClustered
///     instead of 57/xlBarClustered) and had to be fixed on that side alone.
///   - WordChartTypeMap was missing "barStacked" entirely, so Word could not
///     produce a stacked bar chart while the other two apps could.
/// Both are why this table is now single-source. Add a chart type HERE, and
/// to each app's tools.ts chartType enum - ChartTypesTests guards that the
/// two stay in step.
///
/// Plain int values, no Office interop type anywhere - so unlike ShapeTypes
/// this needed no special handling to cross the assembly boundary; it was
/// already int-valued in all three apps.
```

## Excel-only types (#128)

`ExcelOnly` (`scatter` -4169, `radar` -4151, `bubble` 15) and `ForExcel` (ByName plus ExcelOnly) are what Excel's `add_chart`, `edit_chart` and `seriesOptions` accept. Word and PowerPoint keep `ByName`: their charts come from an embedded data sheet and the three new types were only tried in Excel. All three work through `Chart.ChartType` on an existing chart. Scatter takes its X values from the first column (it must be numbers), bubble needs three columns. The 3-D variants (54, 55, 60, -4100 to -4102, -4098) also work but are not offered yet. Sunburst, treemap, waterfall, histogram and funnel cannot be created through the object model (`AddChart2` answers "not implemented"). `ChartTypesTests` pins the codes and checks that every chartType enum in Excel's `tools.ts` lists exactly `ForExcel`.

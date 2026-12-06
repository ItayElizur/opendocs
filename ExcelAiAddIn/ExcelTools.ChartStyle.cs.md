# ExcelTools.ChartStyle.cs

edit_chart's styling and structure properties (#128). `OfficeAi.Shared/ChartEditArgs.cs` checks the call's shape first and throws for an unknown property, a value of the wrong type or outside its list; this file only writes COM properties.

- **Order.** `ApplyChartPreStyle` (`chartStyle`, `chartColor`) runs right after the chart type is set, before title, legend and colours: applying a style resets the colours and fonts set earlier. `ApplyChartExtras` runs last; `addSeries` goes before `seriesOptions`, so a series added in the same call can be given options.
- **Pie and doughnut.** They have no axes. `Axes()` returns an object that fails on first use ("This object is no longer valid"), so `Axis` asks `HasAxis` first and says the chart type has none. `seriesColors` colours a whole series, which does nothing visible on a pie; `pointColors` colours the slices of the first series, one per point.
- **Combo.** A `chartType` on one series in `seriesOptions` makes Excel report the chart as a combination (-4111); `read_chart` says so.
- **Legend title.** Excel's legend has no title property, so the argument check refuses `legend` as an object.
- **Checked live** in a hidden Excel through the add-in's own `Execute`: style 201 and palette 12, axis titles, gridlines, axis scale and number format, data label position, gap width, title font, chart and plot area fill, combo with a secondary axis and a trendline, an added series, pie slice colours, explode and first-slice angle, move, resize and placement, and the refusals. Not exercised: the model's use of these arguments, and error bars (a first attempt failed, probably wrong arguments).
- **Known gaps.** An added series has no category labels (`categoryRange` does not reach it). `dataLabelPosition` turns labels on for every series; not every position fits every chart type, and Excel rejects the ones that do not.

# ChartEditArgs.cs

The argument check for Excel's `edit_chart` (#128). It exists because the old handler read each property only when it had the expected type and skipped it otherwise, so `legend` as an object (a legend title the model wanted) and `seriesColors` as a list (colours for a pie) came back as success while nothing changed.

- One table of properties and their shapes (`Props`): strings, numbers (`null` allowed where "automatic" is meaningful), booleans, enums, lists and objects, nested. An unknown key at any level fails and lists the valid ones; a wrong type names the property path and what it must be.
- Two properties get a message of their own: `legend` as an object (Excel's legend has no title; use `title`) and `seriesColors` that is not an index-to-colour map (pie slices take `pointColors`).
- `ValidateAdd` is the same check for `add_chart` with `AddProps` (`dataRange`, `categoryRange`, `chartType`, `title`, `name`, `sheet`, `kind`); an `edit_chart` property given to it is refused with a pointer to `edit_chart`. `AddChartProperties_AreTheSameInTheToolSchemaAndTheArgumentCheck` keeps `AddProps` and the `add_chart` schema equal.
- `RequireAxesFor` refuses axis properties (`axisTitles`, `gridlines`, `valueAxis`, `categoryAxis`) when the chart will be a pie or doughnut; the handler calls it before changing anything.
- Pure, so it is unit tested without Excel. `tools.ts`'s `edit_chart` schema and this table list the same properties, and `EditChartProperties_AreTheSameInTheToolSchemaAndTheArgumentCheck` fails when they differ (top-level properties only). Add a property in both.
- `chartColor` takes a palette name (`ChartPalettes.ByName`: `colorful1`-`colorful4` = Excel's numbers 10-13, `accent1`-`accent6` = 14-19, shades of the theme's accent colours, `grey` = 20) or the older numbers 1-26. The numbers were read off a real Excel by the series colours each gives; a model asked for "something colorful" wrote `"colorful1"`. `read_chart` shows the name.
- `ChartFormula.cs` reads a series formula's category argument for `addSeries`.

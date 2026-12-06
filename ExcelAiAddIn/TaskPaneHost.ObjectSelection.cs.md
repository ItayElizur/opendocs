# TaskPaneHost.ObjectSelection.cs

## Why this exists (#126)

The pane learns what is selected from `Application.SheetSelectionChange`, and Excel raises that event for cells only. Selecting a
chart, picture or shape raised nothing, so the pane's scope pill and the context sent to the model stayed on the last cell range.

## How a chart or shape selection is found

There is no event, so the mouse hook already used for #116 (`TaskPaneHost.SheetFocus.cs`) calls `CheckObjectSelection` after a
left-button press or release on the grid window (`EXCEL7`, where charts and shapes are drawn). The call is posted with
`BeginInvoke`, so it runs after Excel has handled the click. Two rules keep it from misbehaving:

- **Only a message taken from the queue counts** (`FocusReturn.HookMessageIsNew`, unit tested). A WH_MOUSE hook is also called for each peek at a queued message (code 3), and Excel peeks at a pending mouse release again and again. The first version started its work from those calls and posted a message each time, so Excel's queue never emptied: one click wrote 2,757 log lines and froze Excel. The press branch (the #116 focus move) uses the same rule.
- **Only the pane of the clicked window reacts**: the grid's top-level window must be the pane's own (`GetAncestor`), so with several workbooks open one click starts one timer, not one per pane. A pane also checks that the active workbook is its own before it reads the selection.

- `Application.Selection` is a `Range`: nothing to do, unless the last thing sent was an object (`_objectSelected`), in which case
  the range is sent again through `OnSelectionChanged`. The next real range event also clears the flag.
- Otherwise `SelectedObjects` reads the objects. Clicking inside a chart makes it the `ActiveChart`; its `Parent` is the
  `ChartObject` that `edit_chart` (`chartPath`) and `delete_visual` (`visualId`) address by name. Any other selection exposes a
  `ShapeRange` with each shape's `Name` and `Type`.
- The page gets `selKind: "objects"` with `sheet` and `objects: [{ name, type }]`. `bootstrap.ts` turns that into the
  `excelObjects` context (names the object and the tools that take its name) and a pill showing the name, or "N shapes".

## Checked

Live in a hidden Excel through reflection: an embedded chart, a click inside the chart (`ChartArea`), a shape, a text box and a
two-shape selection each return the right name and kind, and a cell selection returns nothing. Not exercised: the mouse hook and the
pill in a real pane with a user's mouse.

## Not covered

- Selection that does not come from a click on the grid: Tab between shapes, the Selection Pane, or Esc to deselect. The pane
  catches up at the next click on the grid.
- A chart sheet (not an embedded chart) reports the sheet's name as the chart's name; the tools address embedded chart objects.

# TaskPaneHost.SheetFocus.cs

Issue #116: in Excel, after the user clicks in the pane's chat box and then clicks a worksheet cell, keystrokes still go to the chat box. Word and PowerPoint do not show this.

- Observed live (Excel from the 2026-12 `main`, a window-focus logger sampling `GetGUIThreadInfo` every 30 ms): after a click in the pane, four single clicks on the grid (`EXCEL7`) left keyboard focus in the WebView2 page (`Chrome_WidgetWin_1`) at 150, 300, 600 and 1200 ms. Double-clicking a cell (the in-cell editor, `EXCEL6`) moved focus within 50 ms. Nothing moved focus back to the pane, so the focus-return timer in `PaneHostBase` is not the cause here.
- Cause (not proven): Excel thinks its grid still has focus and does not ask for it again.
- Known upstream: [WebView2Feedback #951](https://github.com/MicrosoftEdge/WebView2Feedback/issues/951) (open since 2021, no fix named). Workarounds there: a hosting-mode environment variable (breaks Tab/arrows in modal dialogs, process-wide), `SetForegroundWindow` on the Excel window, and a `WM_PARENTNOTIFY` override. A `SheetChange` event does not work: clicking the already-selected cell raises none.
- Approach: a `WH_MOUSE` hook on Excel's UI thread. On a left click whose target window is the grid while keyboard focus is inside this pane (`FocusReturn.ClickShouldMoveFocusToSheet`, unit-tested), it posts `SetFocus(grid)` to run after Excel handles the click. Clicks on the cell editor, the formula bar, the ribbon and inside the pane are left alone. The hook is per pane host and is removed with the handle.
- Excel only: the other apps were not seen to need it.
- Not known: the hook has only been compiled, not run, when this was written; see the PR for the live result.

# TaskPaneHost.cs notes

## Calendar view context (issue #87)

In a calendar the pane used to fall back to the mailbox wording because `OnSelectionChanged` only understood
`MailItem`/`MeetingItem`. `PostCalendarContext` now handles an Explorer whose `CurrentView` is a `CalendarView`:
the selected `AppointmentItem` if any, otherwise the dates on screen (`CalendarView.DisplayedDates`) and the
visible calendars.

- Visible calendars come from `NavigationPane.Modules` -> `CalendarModule` -> `NavigationGroups` ->
  `NavigationFolders` with `IsSelected`. That is the closest the object model gets to "the calendars ticked or
  overlaid"; if it throws or is empty the current folder's name is used.
- `selectedDate` (`CalendarView.SelectedStartTime`, the highlighted day) is sent with the view so the month view can say which
  week "this week" is; if reading it throws it is empty. If anything else in `PostCalendarContext` throws, it posts nothing
  and returns false, so the normal path posts its own context instead of the pane keeping a stale one.
- `CalendarView` has no events, so moving to other dates inside the same view raises nothing. The context is
  re-posted on `SelectionChange`, `ViewSwitch` and `FolderSwitch` (hooked in `ThisAddIn.cs`), so it can lag until one
  of those fires. A timer would fix that; not done.
- Not exercised against a live Outlook when written.

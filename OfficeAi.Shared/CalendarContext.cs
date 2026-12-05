using System;
using System.Collections.Generic;
using System.Linq;

namespace OfficeAi.Shared
{
    // Pure helpers for the calendar-view context the Outlook pane sends (TaskPaneHost.OnSelectionChanged).
    public static class CalendarContext
    {
        // CalendarView.DisplayedDates -> first and last day as yyyy-MM-dd; null when nothing is displayed.
        public static (string First, string Last)? Span(IEnumerable<DateTime> displayed)
        {
            if (displayed == null) return null;
            var days = displayed.Select(d => d.Date).ToList();
            if (days.Count == 0) return null;
            return (days.Min().ToString("yyyy-MM-dd"), days.Max().ToString("yyyy-MM-dd"));
        }
    }
}

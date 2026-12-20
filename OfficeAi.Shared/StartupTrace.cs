using System;
using System.Collections.Generic;
using System.Diagnostics;

namespace OfficeAi.Shared
{
    // Milestone timings from the add-in's static constructor to the first pane, for issue #171.
    // Marks are kept in memory and written to DebugLog in one append on Flush, so the trace itself adds
    // almost nothing to what it measures. Always on: a few lines per Office launch. See StartupTrace.cs.md.
    public static class StartupTrace
    {
        private static readonly Stopwatch Clock = Stopwatch.StartNew();
        private static readonly object Lock = new object();
        private static readonly List<string> Labels = new List<string>();
        private static readonly List<long> Times = new List<long>();
        private static readonly HashSet<string> Seen = new HashSet<string>();
        private static bool _headerWritten;

        // Only the first mark with a label counts, so "first pane built" ignores later windows.
        public static void Mark(string label)
        {
            lock (Lock)
            {
                if (Labels.Contains(label) || Seen.Contains(label)) return;
                Labels.Add(label);
                Times.Add(Clock.ElapsedMilliseconds);
            }
        }

        public static void Flush(string app)
        {
            lock (Lock)
            {
                if (Labels.Count == 0) return;
                var lines = new List<string>();
                if (!_headerWritten)
                {
                    _headerWritten = true;
                    // Computed here, after the marks, so the Process lookup is not part of the timings.
                    double sinceStart = -1;
                    try { sinceStart = (DateTime.Now - Process.GetCurrentProcess().StartTime).TotalMilliseconds - Clock.ElapsedMilliseconds; }
                    catch { }
                    lines.Add("StartupTrace " + app + ": first mark came " + (sinceStart < 0 ? "?" : ((long)sinceStart).ToString()) + " ms after process start");
                }
                for (int i = 0; i < Labels.Count; i++)
                {
                    lines.Add("StartupTrace " + app + ": +" + Times[i] + " ms " + Labels[i]);
                    Seen.Add(Labels[i]);
                }
                Labels.Clear();
                Times.Clear();
                DebugLog.Write(string.Join(Environment.NewLine + "           ", lines));
            }
        }
    }
}

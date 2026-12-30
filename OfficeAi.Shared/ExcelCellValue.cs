using System;
using System.Globalization;
using System.Text;

namespace OfficeAi.Shared
{
    /// <summary>
    /// COM-free formatting for Excel cell values read by read_cells and read_range.
    /// Dates detected via Range.get_Value() are formatted in ISO 8601; everything else
    /// keeps the raw Range.Value2 representation so numbers, currency and text are unchanged.
    /// </summary>
    public static class ExcelCellValue
    {
        // OLE Automation day-0 base date (serial 0.x): Excel returns this date part when
        // Range.get_Value() yields a DateTime for a time-only cell.
        private static readonly DateTime OaEpoch = new DateTime(1899, 12, 30);

        /// <summary>Formats one cell from its Range.Value2 (raw) and Range.get_Value() (typed) readings.</summary>
        public static string Format(object rawValue, object typedValue, Func<string> numberFormat = null)
        {
            if (typedValue is DateTime dt)
            {
                return FormatDateTime(dt);
            }
            // Excel hands a time-of-day or duration cell (hh:mm, h:mm AM/PM, [h]:mm:ss) back as a plain double, not a date (checked in
            // real Excel), so the cell's number format is the only way to tell 0.4201 from 10:05:00. numberFormat is lazy: it is a
            // COM call, made only for a double.
            if (rawValue is double d && numberFormat != null && IsTimeFormat(numberFormat()))
            {
                return FormatTime(d);
            }
            return rawValue?.ToString() ?? "";
        }

        /// <summary>True for a number format that shows only a time or a duration: it has an h or s (or an elapsed [h] [m] [s]) and
        /// no day or year. Quoted text, backslash escapes, padding and bracket codes ([Red], [$-F400]) are ignored.</summary>
        public static bool IsTimeFormat(string format)
        {
            if (string.IsNullOrEmpty(format)) return false;
            bool time = false, date = false, quoted = false;
            for (int i = 0; i < format.Length; i++)
            {
                char c = char.ToLowerInvariant(format[i]);
                if (c == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (c == '\\' || c == '_' || c == '*') { i++; continue; }
                if (c == '[')
                {
                    int end = format.IndexOf(']', i);
                    if (end < 0) break;
                    string code = format.Substring(i + 1, end - i - 1).ToLowerInvariant();
                    if (code.Length > 0 && code.Trim('h', 'm', 's').Length == 0) time = true; // elapsed [h] [mm] [ss]
                    i = end;
                    continue;
                }
                if (c == 'h' || c == 's') time = true;
                else if (c == 'd' || c == 'y') date = true;
            }
            return time && !date;
        }

        // 10:05:00; 36:00:00 for a 1.5-day duration. Anything negative or absurd stays a plain number.
        private static string FormatTime(double days)
        {
            if (double.IsNaN(days) || days < 0 || days >= 100000) return days.ToString(CultureInfo.InvariantCulture);
            long total = (long)Math.Round(days * 86400.0);
            return (total / 3600).ToString("00", CultureInfo.InvariantCulture) + ":" + (total % 3600 / 60).ToString("00", CultureInfo.InvariantCulture)
                + ":" + (total % 60).ToString("00", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Formats a single-cell or multi-cell range from parallel Range.Value2 and Range.get_Value() readings.
        /// Accepts both 1-based COM SAFEARRAYs and 0-based managed arrays.
        /// </summary>
        public static string FormatRange(object rawValues, object typedValues, Func<int, int, string> numberFormatAt = null)
        {
            object[,] rawGrid = rawValues as object[,];
            if (rawGrid == null)
            {
                return Format(rawValues, typedValues, numberFormatAt == null ? (Func<string>)null : () => numberFormatAt(1, 1));
            }

            object[,] typedGrid = typedValues as object[,];
            int r0 = rawGrid.GetLowerBound(0);
            int r1 = rawGrid.GetUpperBound(0);
            int c0 = rawGrid.GetLowerBound(1);
            int c1 = rawGrid.GetUpperBound(1);
            bool hasMatchingTyped = typedGrid != null
                && typedGrid.GetLowerBound(0) == r0 && typedGrid.GetUpperBound(0) == r1
                && typedGrid.GetLowerBound(1) == c0 && typedGrid.GetUpperBound(1) == c1;

            var sb = new StringBuilder();
            for (int r = r0; r <= r1; r++)
            {
                for (int c = c0; c <= c1; c++)
                {
                    if (c > c0) sb.Append('\t');
                    int row = r - r0 + 1, col = c - c0 + 1; // 1-based inside the range, as Range.Cells wants
                    sb.Append(Format(rawGrid[r, c], hasMatchingTyped ? typedGrid[r, c] : null, numberFormatAt == null ? (Func<string>)null : () => numberFormatAt(row, col)));
                }
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private static string FormatDateTime(DateTime dt)
        {
            // Round to the second first: a formula a millisecond short of midnight is that midnight, not 23:59:59.
            dt = new DateTime((dt.Ticks + TimeSpan.TicksPerSecond / 2) / TimeSpan.TicksPerSecond * TimeSpan.TicksPerSecond);
            if (dt.Date == OaEpoch)
            {
                return dt.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            }
            if (dt.Hour == 0 && dt.Minute == 0 && dt.Second == 0)
            {
                return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            }
            return dt.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
        }
    }
}

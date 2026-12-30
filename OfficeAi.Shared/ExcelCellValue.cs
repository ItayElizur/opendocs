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
        public static string Format(object rawValue, object typedValue)
        {
            if (typedValue is DateTime dt)
            {
                return FormatDateTime(dt);
            }
            return rawValue?.ToString() ?? "";
        }

        /// <summary>
        /// Formats a single-cell or multi-cell range from parallel Range.Value2 and Range.get_Value() readings.
        /// Accepts both 1-based COM SAFEARRAYs and 0-based managed arrays.
        /// </summary>
        public static string FormatRange(object rawValues, object typedValues)
        {
            object[,] rawGrid = rawValues as object[,];
            if (rawGrid == null)
            {
                return Format(rawValues, typedValues);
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
                    sb.Append(Format(rawGrid[r, c], hasMatchingTyped ? typedGrid[r, c] : null));
                }
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private static string FormatDateTime(DateTime dt)
        {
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

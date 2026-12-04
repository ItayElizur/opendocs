using System.Text;

namespace OfficeAi.Shared
{
    // Renders a table's cells as "[table RxC]" plus one "r<row>: c0=.. | c1=.." line per row,
    // 0-based like edit_table, so a model can address a cell and empty cells stay visible.
    public static class TableText
    {
        public const int MaxRows = 50;
        public const int MaxCols = 20;

        public static string Format(string[,] cells)
        {
            return Format(cells, cells?.GetLength(0) ?? 0, cells?.GetLength(1) ?? 0);
        }

        // cells may hold only the leading (up to MaxRows x MaxCols) part of a larger table, so a huge table
        // need not be read in full; rows/cols are the real size shown in the header.
        public static string Format(string[,] cells, int rows, int cols)
        {
            var sb = new StringBuilder("[table " + rows + "x" + cols + "]");
            int shownRows = System.Math.Min(rows, MaxRows), shownCols = System.Math.Min(cols, MaxCols);
            for (int r = 0; r < shownRows; r++)
            {
                sb.Append("\nr").Append(r).Append(": ");
                for (int c = 0; c < shownCols; c++)
                {
                    if (c > 0) sb.Append(" | ");
                    string t = (cells[r, c] ?? "").Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace('\v', ' ').Trim();
                    sb.Append('c').Append(c).Append('=').Append(t);
                }
                if (cols > shownCols) sb.Append(" (+" + (cols - shownCols) + " more columns)");
            }
            if (rows > shownRows) sb.Append("\n(+" + (rows - shownRows) + " more rows)");
            return sb.ToString();
        }
    }
}

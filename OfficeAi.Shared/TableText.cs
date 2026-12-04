using System.Text;

namespace OfficeAi.Shared
{
    // Renders a table for the model, shared by Word's read_object and PowerPoint's read_slide: a header with the size,
    // then one "[row] a | b | c" line per row. Rows are numbered from 0 like edit_table (the first row is row 0, there
    // is no separate header row) and a cell's column is its position in the line. Empty cells stay empty, a position a
    // merge covers is "(merged)". This form beat markdown and "c0=a | c1=b" in a live comparison: markdown loses the
    // column count in rows with many empty cells, and "cN=" doubles the tokens without making lookups more accurate.
    public static class TableText
    {
        public const int MaxRows = 50;
        public const int MaxCols = 20;
        public const string Merged = "(merged)";

        // PowerPoint answers Cell(r,c) for a position a merge covers with the merged cell itself, so the position
        // reports the same Left/Top as the cell above or to its left. lefts/tops hold what Cell(r,c) reported.
        public static bool IsCovered(float[,] lefts, float[,] tops, int r, int c)
        {
            return (c > 0 && lefts[r, c - 1] == lefts[r, c] && tops[r, c - 1] == tops[r, c])
                || (r > 0 && lefts[r - 1, c] == lefts[r, c] && tops[r - 1, c] == tops[r, c]);
        }

        // A null cell is one a merge covers; "" is an empty cell.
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
                sb.Append("\n[").Append(r).Append("] ");
                for (int c = 0; c < shownCols; c++)
                {
                    if (c > 0) sb.Append(" | ");
                    string cell = cells[r, c];
                    sb.Append(cell == null ? Merged : cell.Replace("|", "/").Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace('\v', ' ').Trim());
                }
                if (cols > shownCols) sb.Append(" (+" + (cols - shownCols) + " more columns)");
            }
            if (rows > shownRows) sb.Append("\n(+" + (rows - shownRows) + " more rows)");
            return sb.ToString();
        }
    }
}

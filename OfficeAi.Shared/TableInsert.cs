using System;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Pure index math for inserting a table row/column (Word and PowerPoint).
    /// </summary>
    public static class TableInsert
    {
        // index is 0-based. 0..count-1 addresses an existing row/column and
        // `before` picks the side; index == count appends. Returns the 1-based
        // existing position to insert before, or null to append (the COM Add()
        // call with no argument - indexing a row that does not exist throws).
        public static int? InsertBefore(int index, bool before, int count, string kind)
        {
            if (index < 0 || index > count)
                throw new ArgumentOutOfRangeException("index", "index must be between 0 and " + (count - 1)
                    + " for " + kind + ", or " + count + " to append after the last (the table has " + count + ").");
            if (index == count) return null;
            if (before) return index + 1;
            return index + 1 < count ? index + 2 : (int?)null;
        }
    }
}

using System.Text;

namespace OfficeAi.Shared
{
    /// <summary>
    /// COM-free wording for list/search results, so the model can tell "nothing exists"
    /// from "the limit or scan cap hid some".
    /// </summary>
    public static class SearchResultNote
    {
        public const int ScanCap = 500;

        /// <summary>True when the loop stopped at the scan cap before it had `limit` matches, so later messages were never checked. It holds with a server-side filter too: unread_only and recipient are still checked in the loop.</summary>
        public static bool IsScanCapped(int scanned, int matches, int limit) => scanned >= ScanCap && matches < limit;

        /// <summary>Text for a result with no items. scanCapped: a client-side scan stopped at its cap.</summary>
        public static string Empty(string folder, bool scanCapped)
        {
            var sb = new StringBuilder("No matching messages in " + folder + " (searched only this folder).");
            if (scanCapped) sb.Append(' ').Append(Partial());
            sb.Append(" Nothing was found: do not describe any message. Try another folder, a wider date range or different words.");
            return sb.ToString();
        }

        /// <summary>Lines to append after a non-empty result; empty string when nothing was cut.</summary>
        public static string Suffix(int count, int limit, bool scanCapped)
        {
            var sb = new StringBuilder();
            if (count >= limit) sb.Append("\nShowing the first " + limit + " results; more may exist (raise limit or narrow the search).");
            if (scanCapped) sb.Append('\n').Append(Partial());
            return sb.ToString();
        }

        private static string Partial() => "Partial: only the newest " + ScanCap + " messages were scanned.";
    }
}

using System.Collections.Generic;
using System.Text;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Reads a chart series' formula, =SERIES(name, categories, values, order). edit_chart's addSeries gives a new series the
    /// first series' category labels, so the new one lines up with the others. Pure. See ChartEditArgs.cs.md.
    /// </summary>
    public static class ChartFormula
    {
        /// <summary>The categories argument of a =SERIES(...) formula ("Sheet1!$A$2:$A$6"), or null when the formula has none.</summary>
        public static string CategoryReference(string seriesFormula)
        {
            List<string> args = Arguments(seriesFormula);
            return args.Count > 1 && args[1].Length > 0 ? args[1] : null;
        }

        // Splits on the commas of the outer call only: a sheet name such as 'Q1, Q2'!A1 has a comma inside quotes.
        private static List<string> Arguments(string formula)
        {
            var args = new List<string>();
            if (string.IsNullOrEmpty(formula)) return args;
            int open = formula.IndexOf('(');
            int close = formula.LastIndexOf(')');
            if (open < 0 || close <= open) return args;
            var current = new StringBuilder();
            char quote = '\0';
            int depth = 0;
            for (int i = open + 1; i < close; i++)
            {
                char c = formula[i];
                if (quote != '\0') { current.Append(c); if (c == quote) quote = '\0'; continue; }
                if (c == '\'' || c == '"') { quote = c; current.Append(c); continue; }
                if (c == '(') depth++;
                if (c == ')') depth--;
                if (c == ',' && depth == 0) { args.Add(current.ToString().Trim()); current.Clear(); continue; }
                current.Append(c);
            }
            args.Add(current.ToString().Trim());
            return args;
        }
    }
}

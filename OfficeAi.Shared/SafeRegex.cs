using System;
using System.Text.RegularExpressions;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Regular expressions whose pattern comes from the model. Tool calls run on the Office app's UI thread, so a pattern like
    /// (a+)+$ on a long paragraph would freeze the app until it finishes: every pattern gets a time limit, and a timeout comes
    /// back as an ordinary error the model can act on.
    /// </summary>
    public static class SafeRegex
    {
        public static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(2);

        private const string TooSlow = "The regular expression took longer than the time limit on one piece of text. Simplify it " +
            "(avoid nested repeats such as (a+)+ and overlapping alternatives).";

        public static Regex Create(string pattern, bool ignoreCase, TimeSpan? timeout = null)
        {
            try
            {
                return new Regex(pattern, ignoreCase ? RegexOptions.IgnoreCase : RegexOptions.None, timeout ?? DefaultTimeout);
            }
            catch (ArgumentException ex)
            {
                throw new ArgumentException("Invalid regular expression: " + ex.Message);
            }
        }

        public static bool IsMatch(Regex re, string input)
        {
            try { return re.IsMatch(input); }
            catch (RegexMatchTimeoutException) { throw new ArgumentException(TooSlow); }
        }

        public static MatchCollection Matches(Regex re, string input)
        {
            try
            {
                MatchCollection matches = re.Matches(input);
                int forceEvaluation = matches.Count; // Matches is lazy: the work, and the timeout, happen here
                return matches;
            }
            catch (RegexMatchTimeoutException) { throw new ArgumentException(TooSlow); }
        }

        public static string Replace(Regex re, string input, string replacement)
        {
            try { return re.Replace(input, replacement); }
            catch (RegexMatchTimeoutException) { throw new ArgumentException(TooSlow); }
        }
    }
}

using System;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Writes the text of a SmartArt node for Word and PowerPoint (both expose it as TextFrame2): paragraph by paragraph,
    /// each takes its direction from Bidi.Resolve, and the spaces and punctuation of a right-to-left paragraph get the
    /// paragraph's language, as for ordinary text. Dynamic, since the two apps' PIAs share no type for a node. Sets only the
    /// paragraph direction, not alignment: the layout owns alignment. Left-to-right text only resets a paragraph that is
    /// currently right-to-left.
    /// </summary>
    public static class SmartArtText
    {
        private const int LeftToRight = 1, RightToLeft = 2; // MsoTextDirection
        private const int EnglishUs = 1033;           // MsoLanguageID

        public static void Set(dynamic node, string text)
        {
            text = TextUtil.NormalizeParagraphBreaks(text);
            dynamic range = node.TextFrame2.TextRange;
            range.Text = text;
            int count = (int)range.Paragraphs.Count;
            TextDirection previous = TextDirection.Neutral;
            for (int i = 1; i <= count; i++)
            {
                dynamic paragraph = range.Paragraphs(i, 1);
                string own = ((string)paragraph.Text).TrimEnd('\r', '\n', '\v');
                previous = Bidi.Resolve(own, previous);
                dynamic format = paragraph.ParagraphFormat;
                switch (previous)
                {
                    case TextDirection.Rtl:
                        format.TextDirection = RightToLeft;
                        int language = Bidi.RtlLanguageId(own);
                        if (language != 0)
                        {
                            foreach (TextSpan span in Bidi.RtlSpans(own))
                                paragraph.Characters(span.Start + 1, span.Length).LanguageID = language;
                            foreach (TextSpan span in Bidi.LatinSpans(own))
                                paragraph.Characters(span.Start + 1, span.Length).LanguageID = EnglishUs;
                        }
                        break;
                    case TextDirection.Ltr:
                        if ((int)format.TextDirection == RightToLeft) format.TextDirection = LeftToRight;
                        // A line with a Hebrew word in it: English, the Hebrew runs Hebrew (as MarkLtrHebrew does for ordinary shapes).
                        int ltrLanguage = Bidi.RtlLanguageId(own);
                        if (ltrLanguage != 0)
                        {
                            paragraph.LanguageID = EnglishUs;
                            foreach (TextSpan span in Bidi.RtlLetterRuns(own))
                                paragraph.Characters(span.Start + 1, span.Length).LanguageID = ltrLanguage;
                        }
                        break;
                }
            }
        }
    }
}

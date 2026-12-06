using System.Collections.Generic;
using System.Runtime.InteropServices;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    public static partial class WordTools
    {
        // A COM text write never flips a paragraph's reading order for Hebrew, so each write sets it from the
        // paragraph's own text. ReadingOrder also mirrors a left/right alignment and keeps centered or justified,
        // so alignment is never written. See WordTools.Direction.cs.md.
        private static void ApplyAutoDirection(Word.Range range)
        {
            // A collapsed range (a deleted block, an empty line) has no text of its own; Paragraphs would return the
            // neighbouring paragraph and flip it.
            if (range.Start == range.End) return;
            // A paragraph with no letters follows the one before it (Bidi.Resolve); the first keeps what the document gave it.
            TextDirection previous = TextDirection.Neutral;
            foreach (Word.Paragraph paragraph in range.Paragraphs)
            {
                // The text is already written, so a refused direction must not turn a successful edit into an error.
                try
                {
                    previous = Bidi.Resolve(paragraph.Range.Text, previous);
                    switch (previous)
                    {
                        case TextDirection.Rtl:
                            paragraph.ReadingOrder = Word.WdReadingOrder.wdReadingOrderRtl;
                            MarkRtlNeutrals(paragraph.Range);
                            break;
                        case TextDirection.Ltr:
                            paragraph.ReadingOrder = Word.WdReadingOrder.wdReadingOrderLtr;
                            break;
                    }
                }
                catch (COMException) { }
            }
        }

        // Spaces and punctuation next to Hebrew get a right-to-left run, as typing in Hebrew gives them; left in the
        // Latin run, Word puts the space of "iPhone הוא" on the wrong side. Only Selection has RtlRun, so the user's
        // selection is restored afterwards. See WordTools.Direction.cs.md.
        // shortcut: main text only (Select on another story would switch the view) and plain-text paragraphs (offsets
        // must match Range positions); headers, text boxes and footnotes keep the default run direction until needed.
        private static void MarkRtlNeutrals(Word.Range paragraph)
        {
            if (paragraph.StoryType != Word.WdStoryType.wdMainTextStory) return;
            string text = paragraph.Text;
            // A table cell's text ends with "\r\a" (two characters) but its range counts the end-of-cell mark once.
            if (text != null && text.EndsWith("\r\a")) text = text.Substring(0, text.Length - 1);
            if (text == null || text.Length != paragraph.End - paragraph.Start) return;
            List<TextSpan> spans = Bidi.RtlSpans(text);
            if (spans.Count == 0) return;
            Word.Document doc = paragraph.Document;
            Word.Selection selection = doc.ActiveWindow.Selection;
            int selStart = selection.Start, selEnd = selection.End;
            try
            {
                foreach (TextSpan span in spans)
                {
                    doc.Range(paragraph.Start + span.Start, paragraph.Start + span.Start + span.Length).Select();
                    selection.RtlRun();
                }
            }
            finally { doc.Range(selStart, selEnd).Select(); }
        }
    }
}

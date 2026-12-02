using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    // Real COM tool execution against the live Word document, called from the
    // WebView2-hosted AgentLoop via the JSON WebMessage bridge.
    public static partial class WordTools
    {
        // Restricted-HTML insertion: a fixed, small supported set (no tables, images,
        // or attributes; lists may nest to Word's 9 levels). Parsed via XElement.Parse rather than a regex/
        // hand scanner for well-formedness checking, and validated against the
        // supported tag set before any Word write happens, so a bad fragment can't
        // leave a partial insert.
        private static readonly HashSet<string> HtmlBlockTags = new HashSet<string> { "p", "h1", "h2", "h3", "ul", "ol" };
        private static readonly HashSet<string> HtmlInlineTags = new HashSet<string> { "b", "strong", "i", "em", "u", "br" };

        private static System.Xml.Linq.XElement ParseHtmlFragment(string html)
        {
            // Normalize the most likely void-element mistake before parsing,
            // rather than failing the call over it.
            string normalized = System.Text.RegularExpressions.Regex.Replace(
                html, "<br\\s*>", "<br/>", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            System.Xml.Linq.XElement root;
            try
            {
                root = System.Xml.Linq.XElement.Parse("<root>" + normalized + "</root>");
            }
            catch (System.Xml.XmlException ex)
            {
                throw new ArgumentException("Malformed HTML fragment (must be well-formed XHTML - closed tags, <br/> not <br>): " + ex.Message);
            }
            ValidateHtmlTags(root.Elements(), true);
            return root;
        }

        private static void ValidateHtmlTags(IEnumerable<System.Xml.Linq.XElement> elements, bool isBlockContext)
        {
            foreach (System.Xml.Linq.XElement child in elements)
            {
                string tag = child.Name.LocalName.ToLowerInvariant();
                if (isBlockContext)
                {
                    if (tag == "li") continue; // only valid directly inside ul/ol, checked below
                    if (!HtmlBlockTags.Contains(tag))
                        throw new ArgumentException("Unsupported HTML tag '<" + tag + ">'. Supported: " +
                            string.Join(", ", HtmlBlockTags) + ", li (inside ul/ol), " + string.Join(", ", HtmlInlineTags) + ".");
                    if (tag == "ul" || tag == "ol")
                    {
                        foreach (HtmlListItem item in HtmlLists.Flatten(child))
                            ValidateHtmlTags(item.Inline.OfType<System.Xml.Linq.XElement>(), false);
                    }
                    else
                    {
                        ValidateHtmlTags(child.Elements(), false);
                    }
                }
                else
                {
                    if (!HtmlInlineTags.Contains(tag))
                        throw new ArgumentException("Unsupported HTML tag '<" + tag + ">' in inline content. Supported inline: " +
                            string.Join(", ", HtmlInlineTags) + ".");
                    if (tag != "br") ValidateHtmlTags(child.Elements(), false);
                }
            }
        }

        // Writes one paragraph's inline content into `cursor` (collapsed at the start
        // of an empty paragraph). Word.Range is a COM reference type, so Collapse/Text
        // mutate the caller's own range - no ref parameter is needed for the
        // recursion to see the cursor advance.
        private static void WriteInlineNodes(Word.Range cursor, IEnumerable<System.Xml.Linq.XNode> nodes, bool bold, bool italic, bool underline)
        {
            foreach (System.Xml.Linq.XNode node in nodes)
            {
                System.Xml.Linq.XText textNode = node as System.Xml.Linq.XText;
                if (textNode != null)
                {
                    string text = textNode.Value;
                    if (text.Length == 0) continue;
                    cursor.Text = text;
                    cursor.Font.Bold = bold ? 1 : 0;
                    cursor.Font.Italic = italic ? 1 : 0;
                    cursor.Font.Underline = underline ? Word.WdUnderline.wdUnderlineSingle : Word.WdUnderline.wdUnderlineNone;
                    cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    continue;
                }
                System.Xml.Linq.XElement el = node as System.Xml.Linq.XElement;
                if (el == null) continue;
                string tag = el.Name.LocalName.ToLowerInvariant();
                if (tag == "br")
                {
                    // A soft line break within the same paragraph, not a new paragraph.
                    cursor.InsertBreak(Word.WdBreakType.wdLineBreak);
                    cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    continue;
                }
                WriteInlineNodes(cursor, el.Nodes(),
                    bold || tag == "b" || tag == "strong",
                    italic || tag == "i" || tag == "em",
                    underline || tag == "u");
            }
        }

        // The new paragraph inherits the previous one's list, and Apply*Default toggles an
        // existing list off, so only apply when the paragraph is not already the wanted kind.
        internal static void ApplyListIfNeeded(Word.Range range, ListWant want)
        {
            ListStep step = ListToggle.Decide((int)range.ListFormat.ListType, want);
            if (step == ListStep.None) return;
            if (step == ListStep.RemoveThenApply) range.ListFormat.RemoveNumbers();
            if (want == ListWant.Bullet) range.ListFormat.ApplyBulletDefault();
            else range.ListFormat.ApplyNumberDefault();
        }

        // Word's default bullet/number templates have ONE level, and ListLevelNumber throws
        // (0x800A1200) on them, so list items use a nine-level outline template of our own, one per
        // kind, kept in the document by name. Apply*Default is never called here, so there is no
        // toggle-off to guard against (see ApplyListIfNeeded for the flat tools that still use it).
        private static Word.ListTemplate GetHtmlListTemplate(Word.Document doc, bool ordered)
        {
            string name = ordered ? "OpenDocsAi_ol" : "OpenDocsAi_ul";
            foreach (Word.ListTemplate existing in doc.ListTemplates)
                if (existing.Name == name) return existing;
            object outline = true, nameArg = name;
            Word.ListTemplate t = doc.ListTemplates.Add(ref outline, ref nameArg);
            for (int l = 1; l <= HtmlLists.MaxDepth; l++)
            {
                Word.ListLevel lv = t.ListLevels[l];
                if (ordered)
                {
                    lv.NumberStyle = l % 3 == 1 ? Word.WdListNumberStyle.wdListNumberStyleArabic
                        : l % 3 == 2 ? Word.WdListNumberStyle.wdListNumberStyleLowercaseLetter
                        : Word.WdListNumberStyle.wdListNumberStyleLowercaseRoman;
                    lv.NumberFormat = "%" + l + ".";
                }
                else
                {
                    lv.NumberFormat = l % 3 == 1 ? "" : l % 3 == 2 ? "o" : "";
                    lv.NumberStyle = Word.WdListNumberStyle.wdListNumberStyleBullet;
                    lv.Font.Name = l % 3 == 1 ? "Symbol" : l % 3 == 2 ? "Courier New" : "Wingdings";
                }
                lv.NumberPosition = 18f * (l - 1);
                lv.TextPosition = 18f * (l + 1);
                lv.TabPosition = 18f * (l + 1);
                lv.TrailingCharacter = Word.WdTrailingCharacter.wdTrailingTab;
                lv.StartAt = 1;
                if (l > 1) lv.ResetOnHigher = l - 1;
            }
            return t;
        }

        // The outline templates above report ListType wdListOutlineNumbering even for bullets, so ask the level.
        internal static bool IsBulletItem(Word.Range range)
        {
            Word.ListFormat lf = range.ListFormat;
            return lf.ListType == Word.WdListType.wdListBullet ||
                (lf.ListTemplate != null && lf.ListTemplate.ListLevels[lf.ListLevelNumber].NumberStyle == Word.WdListNumberStyle.wdListNumberStyleBullet);
        }

        // A new top-level list must not continue the previous list's numbering; every other
        // item continues it, so 1. / a. / 2. numbers across an inner list.
        private static void ApplyHtmlListItem(Word.Range range, HtmlListItem item)
        {
            object cont = !item.StartsList;
            object applyTo = Word.WdListApplyTo.wdListApplyToSelection;
            object behavior = Word.WdDefaultListBehavior.wdWord10ListBehavior;
            range.ListFormat.ApplyListTemplate(GetHtmlListTemplate(range.Document, item.Ordered), ref cont, ref applyTo, ref behavior);
            range.ListFormat.ListLevelNumber = item.Depth;
        }

        // Opens the next new empty paragraph at `cursor` and leaves it collapsed inside it. The first one goes
        // BEFORE the paragraph `cursor` sits at the start of (InsertParagraphAfter there put the text into that
        // paragraph and left an empty one behind); later ones split after the text just written.
        private static void NewParagraphAt(Word.Range cursor, ref bool openBefore)
        {
            if (openBefore)
            {
                cursor.InsertParagraphBefore();
                cursor.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                // The new paragraph copies the one it went before: a heading must not turn body text or list items
                // into headings. A heading tag sets its own style afterwards.
                cursor.set_Style(Word.WdBuiltinStyle.wdStyleNormal);
                openBefore = false;
                return;
            }
            cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            cursor.InsertParagraphAfter();
            cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
        }

        // At the end of the document there is no paragraph after `at` to go before, so new paragraphs append.
        private static bool StartsParagraph(Word.Range at) => at.Start < at.Document.Content.End - 1;

        // Inserts a validated HTML fragment (see ParseHtmlFragment) as new paragraphs at `at`. `insertBeforeAt`
        // forces the first one before the paragraph `at` is in (replace_blocks at the end of the document).
        private static void InsertHtmlFragment(Word.Range at, string html, bool insertBeforeAt = false)
        {
            System.Xml.Linq.XElement root = ParseHtmlFragment(html);
            Word.Range cursor = at;
            bool openBefore = insertBeforeAt || StartsParagraph(at);
            foreach (System.Xml.Linq.XElement block in root.Elements())
            {
                string tag = block.Name.LocalName.ToLowerInvariant();
                if (tag == "ul" || tag == "ol")
                {
                    foreach (HtmlListItem item in HtmlLists.Flatten(block))
                    {
                        NewParagraphAt(cursor, ref openBefore);
                        Word.Paragraph para = cursor.Paragraphs[1];
                        WriteInlineNodes(cursor, item.Inline, false, false, false);
                        ApplyHtmlListItem(para.Range, item);
                        ApplyAutoDirection(para.Range);
                    }
                }
                else
                {
                    NewParagraphAt(cursor, ref openBefore);
                    Word.Paragraph para = cursor.Paragraphs[1];
                    WriteInlineNodes(cursor, block.Nodes(), false, false, false);
                    // A new paragraph inherits the previous list item's list; a heading/paragraph is not a list item.
                    if (para.Range.ListFormat.ListType != Word.WdListType.wdListNoNumbering) para.Range.ListFormat.RemoveNumbers();
                    if (tag.Length == 2 && tag[0] == 'h')
                    {
                        para.Range.set_Style("Heading " + tag[1]);
                    }
                    ApplyAutoDirection(para.Range);
                }
            }
        }

    }
}


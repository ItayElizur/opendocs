using System;
using System.Collections.Generic;
using System.Linq;
using System.Security;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeAi.Shared
{
    /// <summary>What WordXml.Build made, plus what the Word tool needs to know to finish the insert.</summary>
    public sealed class WordXmlBuild
    {
        /// <summary>A flat OPC package for Word's Range.InsertXML into the start of an existing paragraph: it ends with an
        /// empty paragraph that merges into that one, so that paragraph keeps its own text and formatting.</summary>
        public string XmlForExistingParagraph;
        /// <summary>The same without the empty paragraph at the end, for an empty paragraph made for the insert: the last
        /// paragraph takes its place.</summary>
        public string XmlForEmptyParagraph;
        public bool FirstBlockIsList;
        public bool FirstListOrdered;
        /// <summary>Every item of the first block when that block is a list, nested ones included, in document order.
        /// The Word tool joins them to an existing list before them.</summary>
        public List<ListItemPosition> FirstListItems = new List<ListItemPosition>();
        public bool EndsWithTable;
    }

    /// <summary>A list item's place in what WordXml built: its paragraph number among the paragraphs outside tables (counting
    /// from the first inserted one) and its depth (1 = top level).</summary>
    public sealed class ListItemPosition
    {
        public int Offset;
        public int Depth;
    }

    /// <summary>
    /// Builds the Word XML (WordprocessingML) for a validated HtmlFragment: paragraphs, headings, lists with their own
    /// numbering definitions, tables, and b/i/u/br runs. Pure, so it is unit tested without Word. Why XML and not an
    /// HTML file: Range.InsertXML takes a string (no temp file), is fast, and lets this code decide which characters are
    /// right-to-left runs (Bidi.RtlRunFlags, the rule Word's own HTML import follows). See WordXml.cs.md.
    /// </summary>
    public static class WordXml
    {
        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private sealed class Context
        {
            public readonly StringBuilder Body = new StringBuilder();
            public readonly StringBuilder AbstractNums = new StringBuilder();
            public readonly StringBuilder Nums = new StringBuilder();
            public int Lists;
            public int ParagraphsOutsideTables;
            public TextDirection LastDirection;   // the previous paragraph's, for a paragraph with no letters (Bidi.Resolve)
            public bool UsesNumbering => Lists > 0;
        }

        private struct Segment
        {
            public string Text;
            public bool Bold, Italic, Underline, LineBreak;
        }

        /// <summary>Builds both XML variants (see WordXmlBuild) so the caller has them, and any error, before it changes the
        /// document. Expects a fragment HtmlFragment.Parse accepted.</summary>
        public static WordXmlBuild Build(XElement root)
        {
            var result = new WordXmlBuild();
            var c = new Context();
            bool first = true;
            string lastTag = null;
            foreach (XElement block in root.Elements())
            {
                string tag = block.Name.LocalName.ToLowerInvariant();
                lastTag = tag;
                switch (tag)
                {
                    case "p":
                        Paragraph(c, block.Nodes(), null, 0, -1, false);
                        break;
                    case "h1": case "h2": case "h3":
                        Paragraph(c, block.Nodes(), "Heading" + tag[1], 0, -1, false);
                        break;
                    case "ul": case "ol":
                        if (first)
                        {
                            result.FirstBlockIsList = true;
                            result.FirstListOrdered = tag == "ol";
                        }
                        List(c, block, 1, first ? result.FirstListItems : null);
                        break;
                    case "table":
                        Table(c, block);
                        break;
                    default:
                        throw new ArgumentException("Unsupported HTML tag '<" + tag + ">'.");
                }
                first = false;
            }
            result.EndsWithTable = lastTag == "table";
            result.XmlForEmptyParagraph = Package(c);
            c.Body.Append("<w:p/>");
            result.XmlForExistingParagraph = Package(c);
            return result;
        }

        // ---- paragraphs and runs ----

        private static void Paragraph(Context c, IEnumerable<XNode> nodes, string style, int ilvl, int numId, bool bold)
        {
            c.Body.Append(ParagraphXml(nodes, style, ilvl, numId, bold, ref c.LastDirection));
            c.ParagraphsOutsideTables++;
        }

        private static string ParagraphXml(IEnumerable<XNode> nodes, string style, int ilvl, int numId, bool bold, ref TextDirection previous)
        {
            var segments = new List<Segment>();
            Flatten(nodes, bold, false, false, segments);
            var plain = new StringBuilder();
            foreach (Segment s in segments) plain.Append(s.LineBreak ? "\n" : s.Text);
            string text = plain.ToString();
            // Only right-to-left is written. Left to right takes the document's own default; Word drops an explicit
            // <w:bidi w:val="0"/> on insert, so the Word tool fixes English paragraphs by hand in a document whose default is
            // right to left (WordTools.Insert.cs). A paragraph with no letters follows the one before it (Bidi.Resolve); the
            // first one of a write keeps the document's default.
            previous = Bidi.Resolve(text, previous);
            bool rtl = previous == TextDirection.Rtl;
            bool[] flags = rtl ? Bidi.RtlRunFlags(text) : null;

            var sb = new StringBuilder("<w:p>");
            if (style != null || numId >= 0 || rtl)
            {
                sb.Append("<w:pPr>");
                if (style != null) sb.Append("<w:pStyle w:val=\"").Append(style).Append("\"/>");
                if (numId >= 0) sb.Append("<w:numPr><w:ilvl w:val=\"").Append(ilvl).Append("\"/><w:numId w:val=\"").Append(numId).Append("\"/></w:numPr>");
                if (rtl) sb.Append("<w:bidi/>");
                sb.Append("</w:pPr>");
            }
            int pos = 0;
            foreach (Segment s in segments)
            {
                if (s.LineBreak) { sb.Append("<w:r><w:br/></w:r>"); pos++; continue; }
                int i = 0;
                while (i < s.Text.Length)
                {
                    int j = i + 1;
                    if (flags != null) while (j < s.Text.Length && flags[pos + j] == flags[pos + i]) j++;
                    else j = s.Text.Length;
                    sb.Append(Run(s.Text.Substring(i, j - i), flags != null && flags[pos + i], s.Bold, s.Italic, s.Underline));
                    i = j;
                }
                pos += s.Text.Length;
            }
            return sb.Append("</w:p>").ToString();
        }

        private static void Flatten(IEnumerable<XNode> nodes, bool bold, bool italic, bool underline, List<Segment> into)
        {
            foreach (XNode node in nodes)
            {
                XText t = node as XText;
                if (t != null)
                {
                    // HTML treats a newline as a space; invalid XML characters cannot be written at all.
                    string text = Clean(t.Value);
                    if (text.Length > 0) into.Add(new Segment { Text = text, Bold = bold, Italic = italic, Underline = underline });
                    continue;
                }
                XElement e = node as XElement;
                if (e == null) continue;
                string tag = e.Name.LocalName.ToLowerInvariant();
                if (tag == "br") { into.Add(new Segment { LineBreak = true }); continue; }
                Flatten(e.Nodes(), bold || tag == "b" || tag == "strong", italic || tag == "i" || tag == "em", underline || tag == "u", into);
            }
        }

        private static string Clean(string s)
        {
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                if (ch == '\r' || ch == '\n') sb.Append(' ');
                else if (ch == '\t' || XmlConvert.IsXmlChar(ch) && ch >= ' ') sb.Append(ch);
                else if (char.IsHighSurrogate(ch) || char.IsLowSurrogate(ch)) sb.Append(ch);
            }
            return sb.ToString();
        }

        // Properties in the order the schema wants them: b, bCs, i, iCs, u, rtl. The complex-script twins (bCs, iCs) are what
        // Word draws a right-to-left run with.
        private static string Run(string text, bool rtl, bool bold, bool italic, bool underline)
        {
            var rpr = new StringBuilder();
            if (bold) rpr.Append("<w:b/><w:bCs/>");
            if (italic) rpr.Append("<w:i/><w:iCs/>");
            if (underline) rpr.Append("<w:u w:val=\"single\"/>");
            if (rtl) rpr.Append("<w:rtl/>");
            var sb = new StringBuilder("<w:r>");
            if (rpr.Length > 0) sb.Append("<w:rPr>").Append(rpr).Append("</w:rPr>");
            string[] parts = text.Split('\t');
            for (int i = 0; i < parts.Length; i++)
            {
                if (i > 0) sb.Append("<w:tab/>");
                if (parts[i].Length > 0) sb.Append("<w:t xml:space=\"preserve\">").Append(SecurityElement.Escape(parts[i])).Append("</w:t>");
            }
            return sb.Append("</w:r>").ToString();
        }

        // ---- lists ----

        // Each <ul>/<ol> element is its own Word list (own numbering definition), so a nested list restarts at 1 under every
        // parent item while the outer items keep counting across it: 1. A / a. x / b. y / 2. B. The structure was validated by
        // HtmlFragment.Parse (children are <li>, depth at most 9, a nested list comes after the item's text).
        private static void List(Context c, XElement list, int depth, List<ListItemPosition> positions)
        {
            int numId = NewList(c, list.Name.LocalName.ToLowerInvariant() == "ol");
            foreach (XElement li in list.Elements())
            {
                var inline = new List<XNode>();
                var nested = new List<XElement>();
                foreach (XNode n in li.Nodes())
                {
                    XElement e = n as XElement;
                    string t = e == null ? null : e.Name.LocalName.ToLowerInvariant();
                    if (t == "ul" || t == "ol") nested.Add(e); else inline.Add(n);
                }
                if (positions != null) positions.Add(new ListItemPosition { Offset = c.ParagraphsOutsideTables, Depth = depth });
                Paragraph(c, inline, "ListParagraph", depth - 1, numId, false);
                foreach (XElement child in nested) List(c, child, depth + 1, positions);
            }
        }

        // Same look as the add-in's own list templates: 1. a. i. for numbers; a disc, "o" and a square for bullets, repeating
        // every third level, each level indented 18 pt further.
        private static int NewList(Context c, bool ordered)
        {
            int id = ++c.Lists;
            var a = c.AbstractNums;
            // The nsid is the list's identity. Every insert numbers its lists from 1, and without a unique nsid Word treats a
            // list from a later insert as the same list as an earlier one (a bullet list came out numbered "5.").
            a.Append("<w:abstractNum w:abstractNumId=\"").Append(id - 1).Append("\"><w:nsid w:val=\"")
             .Append(Guid.NewGuid().ToString("N").Substring(0, 8).ToUpperInvariant()).Append("\"/><w:multiLevelType w:val=\"multilevel\"/>");
            for (int level = 1; level <= HtmlLists.MaxDepth; level++)
            {
                int kind = level % 3;
                a.Append("<w:lvl w:ilvl=\"").Append(level - 1).Append("\"><w:start w:val=\"1\"/>");
                string rpr = "";
                if (ordered)
                {
                    a.Append("<w:numFmt w:val=\"").Append(kind == 1 ? "decimal" : kind == 2 ? "lowerLetter" : "lowerRoman").Append("\"/>");
                    a.Append("<w:lvlText w:val=\"%").Append(level).Append(".\"/>");
                }
                else
                {
                    string font = kind == 1 ? "Symbol" : kind == 2 ? "Courier New" : "Wingdings";
                    a.Append("<w:numFmt w:val=\"bullet\"/><w:lvlText w:val=\"").Append(kind == 1 ? "" : kind == 2 ? "o" : "").Append("\"/>");
                    rpr = "<w:rPr><w:rFonts w:ascii=\"" + font + "\" w:hAnsi=\"" + font + "\" w:cs=\"" + font + "\" w:hint=\"default\"/></w:rPr>";
                }
                a.Append("<w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"").Append(360 * (level + 1)).Append("\" w:hanging=\"720\"/></w:pPr>").Append(rpr).Append("</w:lvl>");
            }
            a.Append("</w:abstractNum>");
            c.Nums.Append("<w:num w:numId=\"").Append(id).Append("\"><w:abstractNumId w:val=\"").Append(id - 1).Append("\"/></w:num>");
            return id;
        }

        // ---- tables ----

        // Plain table: thin single borders, no table style, full width, equal columns; <th> cells are bold. The table runs
        // right to left (first column at the right) when its text does. One paragraph per cell; <br/> is a line break.
        private static void Table(Context c, XElement table)
        {
            var rows = new List<List<XElement>>();
            foreach (XElement tr in HtmlFragment.Rows(table)) rows.Add(tr.Elements().ToList());
            int cols = rows.Count == 0 ? 0 : rows.Max(r => r.Count);
            if (cols == 0) throw new ArgumentException("A <table> needs at least one row with at least one <td> or <th>.");

            var allText = new StringBuilder();
            foreach (List<XElement> row in rows) foreach (XElement cell in row) allText.Append(cell.Value).Append(' ');
            bool rtl = Bidi.DetectDirection(allText.ToString()) == TextDirection.Rtl;

            int width = 9360 / cols;
            var sb = c.Body;
            sb.Append("<w:tbl><w:tblPr>");
            if (rtl) sb.Append("<w:bidiVisual/>");
            sb.Append("<w:tblW w:w=\"5000\" w:type=\"pct\"/><w:tblBorders>");
            foreach (string edge in new[] { "top", "left", "bottom", "right", "insideH", "insideV" })
                sb.Append("<w:").Append(edge).Append(" w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>");
            sb.Append("</w:tblBorders></w:tblPr><w:tblGrid>");
            for (int i = 0; i < cols; i++) sb.Append("<w:gridCol w:w=\"").Append(width).Append("\"/>");
            sb.Append("</w:tblGrid>");
            foreach (List<XElement> row in rows)
            {
                sb.Append("<w:tr>");
                for (int i = 0; i < cols; i++)
                {
                    XElement cell = i < row.Count ? row[i] : null;
                    bool header = cell != null && cell.Name.LocalName.ToLowerInvariant() == "th";
                    sb.Append("<w:tc><w:tcPr><w:tcW w:w=\"").Append(width).Append("\" w:type=\"dxa\"/></w:tcPr>");
                    TextDirection cellDirection = rtl ? TextDirection.Rtl : TextDirection.Neutral; // an empty or number-only cell follows its table
                    sb.Append(ParagraphXml(cell == null ? new XNode[0] : cell.Nodes(), null, 0, -1, header, ref cellDirection));
                    sb.Append("</w:tc>");
                }
                sb.Append("</w:tr>");
            }
            sb.Append("</w:tbl>");
        }

        // ---- package ----

        // The styles part holds only the names, so Heading1-3 and ListParagraph resolve to the document's own styles (checked
        // in Word: a customised Heading 1 is used, no styles are added). Without it the style ids are ignored.
        private static string Package(Context c)
        {
            const string rels = "http://schemas.openxmlformats.org/package/2006/relationships";
            const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" standalone=\"yes\"?><pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\">");
            sb.Append("<pkg:part pkg:name=\"/_rels/.rels\" pkg:contentType=\"application/vnd.openxmlformats-package.relationships+xml\"><pkg:xmlData>")
              .Append("<Relationships xmlns=\"").Append(rels).Append("\"><Relationship Id=\"rId1\" Type=\"").Append(rel).Append("officeDocument\" Target=\"word/document.xml\"/></Relationships></pkg:xmlData></pkg:part>");
            sb.Append("<pkg:part pkg:name=\"/word/document.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"><pkg:xmlData>")
              .Append("<w:document xmlns:w=\"").Append(W).Append("\"><w:body>").Append(c.Body).Append("</w:body></w:document></pkg:xmlData></pkg:part>");
            sb.Append("<pkg:part pkg:name=\"/word/_rels/document.xml.rels\" pkg:contentType=\"application/vnd.openxmlformats-package.relationships+xml\"><pkg:xmlData>")
              .Append("<Relationships xmlns=\"").Append(rels).Append("\"><Relationship Id=\"rId1\" Type=\"").Append(rel).Append("styles\" Target=\"styles.xml\"/>");
            if (c.UsesNumbering) sb.Append("<Relationship Id=\"rId2\" Type=\"").Append(rel).Append("numbering\" Target=\"numbering.xml\"/>");
            sb.Append("</Relationships></pkg:xmlData></pkg:part>");
            sb.Append("<pkg:part pkg:name=\"/word/styles.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"><pkg:xmlData><w:styles xmlns:w=\"").Append(W).Append("\">");
            foreach (string[] st in new[] { new[] { "Heading1", "heading 1" }, new[] { "Heading2", "heading 2" }, new[] { "Heading3", "heading 3" }, new[] { "ListParagraph", "List Paragraph" } })
                sb.Append("<w:style w:type=\"paragraph\" w:styleId=\"").Append(st[0]).Append("\"><w:name w:val=\"").Append(st[1]).Append("\"/><w:basedOn w:val=\"Normal\"/><w:qFormat/></w:style>");
            sb.Append("</w:styles></pkg:xmlData></pkg:part>");
            if (c.UsesNumbering)
                sb.Append("<pkg:part pkg:name=\"/word/numbering.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"><pkg:xmlData><w:numbering xmlns:w=\"").Append(W).Append("\">")
                  .Append(c.AbstractNums).Append(c.Nums).Append("</w:numbering></pkg:xmlData></pkg:part>");
            return sb.Append("</pkg:package>").ToString();
        }
    }
}

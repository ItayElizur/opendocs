using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OfficeAi.Shared
{
    // The restricted HTML the Word insert tools accept, parsed and validated before anything is written to the document
    // (a bad fragment must not leave a partial insert, and replace_blocks deletes first). Parsed with XElement rather
    // than a hand scanner so malformed markup is reported. This is the only place the structure is validated (tags, list
    // nesting, table shape): WordXml builds from the result and trusts it.
    public static class HtmlFragment
    {
        private static readonly HashSet<string> BlockTags = new HashSet<string> { "p", "h1", "h2", "h3", "ul", "ol", "table" };
        private static readonly HashSet<string> InlineTags = new HashSet<string> { "b", "strong", "i", "em", "u", "br" };
        private static readonly HashSet<string> TableWrapperTags = new HashSet<string> { "thead", "tbody", "tfoot" };

        public static XElement Parse(string html)
        {
            // Normalize the most likely mistakes before parsing, rather than failing the call over them.
            string normalized = Regex.Replace(html ?? "", "<br\\s*>", "<br/>", RegexOptions.IgnoreCase).Replace("&nbsp;", " ");
            XElement root;
            try
            {
                root = XElement.Parse("<root>" + normalized + "</root>");
            }
            catch (System.Xml.XmlException ex)
            {
                throw new ArgumentException("Malformed HTML fragment (must be well-formed XHTML - closed tags, <br/> not <br>): " + ex.Message);
            }
            ValidateBlocks(root.Elements());
            return root;
        }

        // Plain text: one paragraph per line (an empty line is an empty paragraph). The text is data, never markup.
        public static XElement FromText(string text)
        {
            var root = new XElement("root");
            foreach (string line in (text ?? "").Split('\n')) root.Add(new XElement("p", line.TrimEnd('\r')));
            return root;
        }

        private static string Supported() =>
            string.Join(", ", BlockTags) + ", li (inside ul/ol), tr/th/td (inside table), " + string.Join(", ", InlineTags);

        private static void ValidateBlocks(IEnumerable<XElement> elements)
        {
            foreach (XElement child in elements)
            {
                string tag = child.Name.LocalName.ToLowerInvariant();
                if (tag == "li") throw new ArgumentException("<li> must be inside a <ul> or <ol>.");
                if (!BlockTags.Contains(tag))
                    throw new ArgumentException("Unsupported HTML tag '<" + tag + ">'. Supported: " + Supported() + ".");
                if (tag == "ul" || tag == "ol")
                {
                    foreach (HtmlListItem item in HtmlLists.Flatten(child))
                        ValidateInline(item.Inline.OfType<XElement>());
                }
                else if (tag == "table") ValidateTable(child);
                else ValidateInline(child.Elements());
            }
        }

        private static void ValidateTable(XElement table)
        {
            int cells = 0;
            foreach (XElement row in Rows(table))
            {
                foreach (XElement cell in row.Elements())
                {
                    string ct = cell.Name.LocalName.ToLowerInvariant();
                    if (ct != "td" && ct != "th")
                        throw new ArgumentException("<tr> may only contain <td> or <th>, found <" + ct + ">.");
                    ValidateInline(cell.Elements());
                    cells++;
                }
            }
            if (cells == 0) throw new ArgumentException("A <table> needs at least one row with at least one <td> or <th>.");
        }

        // The <tr> elements of a table, looking through thead/tbody/tfoot.
        public static IEnumerable<XElement> Rows(XElement table)
        {
            foreach (XElement child in table.Elements())
            {
                string tag = child.Name.LocalName.ToLowerInvariant();
                if (tag == "tr") yield return child;
                else if (TableWrapperTags.Contains(tag))
                {
                    foreach (XElement row in child.Elements())
                    {
                        if (row.Name.LocalName.ToLowerInvariant() != "tr")
                            throw new ArgumentException("<" + tag + "> may only contain <tr>, found <" + row.Name.LocalName + ">.");
                        yield return row;
                    }
                }
                else throw new ArgumentException("<table> may only contain <tr> (or thead/tbody/tfoot with <tr>), found <" + child.Name.LocalName + ">.");
            }
        }

        private static void ValidateInline(IEnumerable<XElement> elements)
        {
            foreach (XElement child in elements)
            {
                string tag = child.Name.LocalName.ToLowerInvariant();
                if (!InlineTags.Contains(tag))
                    throw new ArgumentException("Unsupported HTML tag '<" + tag + ">' in inline content. Supported inline: " + string.Join(", ", InlineTags) + ".");
                if (tag != "br") ValidateInline(child.Elements());
            }
        }
    }
}

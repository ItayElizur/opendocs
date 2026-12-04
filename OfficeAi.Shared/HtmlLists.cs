using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

namespace OfficeAi.Shared
{
    // One list item of a (possibly nested) <ul>/<ol>, in document order.
    public sealed class HtmlListItem
    {
        public bool Ordered;
        public int Depth;                // 1-based
        public bool StartsList;          // first item of a top-level list, or of a list nested in the other kind: numbering must not continue an earlier list
        public List<XNode> Inline;       // the item's own content, nested lists excluded
    }

    public static class HtmlLists
    {
        public const int MaxDepth = 9; // Word's multilevel list limit

        // Flattens a <ul>/<ol> and every list nested in its <li>s into document order.
        // A nested list must follow the item's inline content.
        public static List<HtmlListItem> Flatten(XElement list)
        {
            var items = new List<HtmlListItem>();
            Walk(list, 1, null, items);
            return items;
        }

        private static void Walk(XElement list, int depth, bool? parentOrdered, List<HtmlListItem> items)
        {
            string tag = list.Name.LocalName.ToLowerInvariant();
            if (depth > MaxDepth)
                throw new ArgumentException("Lists nest at most " + MaxDepth + " levels deep (Word's limit), found <" + tag + "> at level " + depth + ".");
            bool first = true;
            foreach (XElement li in list.Elements())
            {
                if (li.Name.LocalName.ToLowerInvariant() != "li")
                    throw new ArgumentException("<" + tag + "> may only contain <li> children, found <" + li.Name.LocalName + ">.");
                var item = new HtmlListItem { Ordered = tag == "ol", Depth = depth, StartsList = first && parentOrdered != (tag == "ol"), Inline = new List<XNode>() };
                first = false;
                items.Add(item);
                var nested = new List<XElement>();
                foreach (XNode n in li.Nodes())
                {
                    XElement e = n as XElement;
                    string t = e == null ? null : e.Name.LocalName.ToLowerInvariant();
                    if (t == "ul" || t == "ol") { nested.Add(e); continue; }
                    if (nested.Count > 0 && !(n is XText x && string.IsNullOrWhiteSpace(x.Value)))
                        throw new ArgumentException("A nested <ul>/<ol> must come after the <li>'s own text, not before other content.");
                    item.Inline.Add(n);
                }
                foreach (XElement child in nested) Walk(child, depth + 1, tag == "ol", items);
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Text;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Writes list paragraphs read from a document as nested HTML, the same shape insert_content and
    /// replace_blocks accept: a child list sits inside its parent's &lt;li&gt;. Each item line starts with
    /// its block index in brackets. Call <see cref="Item"/> per list paragraph and <see cref="End"/> before
    /// any non-list block and at the end.
    /// </summary>
    public sealed class ListHtmlWriter
    {
        private readonly StringBuilder _sb;
        private readonly List<string> _stack = new List<string>();

        public ListHtmlWriter(StringBuilder sb) { _sb = sb ?? throw new ArgumentNullException(nameof(sb)); }

        public bool InList => _stack.Count > 0;

        /// <param name="kind">"ul" or "ol".</param>
        /// <param name="level">1-based; a jump of more than one level is written as one level deeper.</param>
        public void Item(string kind, int level, int index, string contentHtml)
        {
            level = Math.Max(1, Math.Min(level, _stack.Count + 1));
            if (_stack.Count == 0) Open(kind);
            else if (level > _stack.Count)
            {
                _sb.AppendLine();
                Open(kind);
            }
            else
            {
                _sb.AppendLine("</li>");
                while (_stack.Count > level) CloseTop(true);
                if (_stack[_stack.Count - 1] != kind)
                {
                    CloseTop(false);
                    Open(kind);
                }
            }
            _sb.Append('[').Append(index).Append("] <li>").Append(contentHtml);
        }

        public void End()
        {
            if (_stack.Count == 0) return;
            _sb.AppendLine("</li>");
            while (_stack.Count > 0) CloseTop(_stack.Count > 1);
        }

        private void Open(string kind)
        {
            _sb.Append('<').Append(kind).AppendLine(">");
            _stack.Add(kind);
        }

        private void CloseTop(bool closeParentItem)
        {
            string top = _stack[_stack.Count - 1];
            _stack.RemoveAt(_stack.Count - 1);
            _sb.Append("</").Append(top).Append('>');
            if (closeParentItem) _sb.AppendLine("</li>");
            else _sb.AppendLine();
        }
    }
}

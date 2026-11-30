using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Pure, COM-free: turns the model's plain-text body into an HTML fragment. Everything is HTML-escaped; blank lines
    /// separate paragraphs, single newlines become line breaks, and lines starting with "-", "*", "•" or "N."/"N)"
    /// become ul/ol lists, nested by indentation. Shareable by any app that needs plain text -> HTML.
    /// </summary>
    public static class MailHtml
    {
        private static readonly Regex Marker = new Regex(@"^(?:([-*•])|(\d+)[.)])\s+(.*)$", RegexOptions.Compiled);

        private struct Level { public int Indent; public bool Ordered; }

        private static readonly Regex SpaceRun = new Regex(" {2,}", RegexOptions.Compiled);

        // HTML collapses runs of spaces, so keep the ones the source has (alternating with &nbsp; so wrapping still
        // works); a lone space is left alone. Each <p>/<li> carries dir="auto" so Outlook picks its direction.
        private static string Enc(string text) =>
            SpaceRun.Replace(WebUtility.HtmlEncode(text), r =>
            {
                var b = new StringBuilder();
                for (int i = 0; i < r.Length; i++) b.Append(i % 2 == 0 ? " " : "&nbsp;");
                return b.ToString();
            });

        public static string ToHtml(string body)
        {
            if (string.IsNullOrEmpty(body)) return "";
            var sb = new StringBuilder();
            var stack = new List<Level>();
            bool para = false, firstInPara = true, liOpen = false;

            Action closeLi = () => { if (liOpen) { sb.Append("</li>"); liOpen = false; } };
            Action closePara = () => { if (para) { sb.Append("</p>"); para = false; } };
            Action<int> closeTo = depth =>
            {
                while (stack.Count > depth)
                {
                    closeLi();
                    sb.Append(stack[stack.Count - 1].Ordered ? "</ol>" : "</ul>");
                    stack.RemoveAt(stack.Count - 1);
                    liOpen = stack.Count > 0; // the parent li was left open while its child list was open
                }
            };

            foreach (string raw in body.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
            {
                string line = raw.TrimEnd();
                if (line.Length == 0) { closePara(); closeTo(0); firstInPara = true; continue; }

                int indent = 0, i = 0;
                for (; i < line.Length && (line[i] == ' ' || line[i] == '\t'); i++) indent += line[i] == '\t' ? 4 : 1;
                string text = line.Substring(i);

                Match m = Marker.Match(text);
                if (!m.Success)
                {
                    closeTo(0);
                    if (!para) { sb.Append("<p dir=\"auto\">"); para = true; firstInPara = true; }
                    if (!firstInPara) sb.Append("<br>");
                    sb.Append(Enc(text));
                    firstInPara = false;
                    continue;
                }

                closePara();
                bool ordered = m.Groups[2].Success;
                while (stack.Count > 0 && stack[stack.Count - 1].Indent > indent) closeTo(stack.Count - 1);
                if (stack.Count > 0 && stack[stack.Count - 1].Indent == indent && stack[stack.Count - 1].Ordered != ordered) closeTo(stack.Count - 1);
                if (stack.Count > 0 && stack[stack.Count - 1].Indent == indent) closeLi();
                if (stack.Count == 0 || stack[stack.Count - 1].Indent < indent)
                {
                    sb.Append(ordered ? "<ol" : "<ul");
                    if (ordered && m.Groups[2].Value != "1") sb.Append(" start=\"" + m.Groups[2].Value + "\"");
                    sb.Append(">");
                    stack.Add(new Level { Indent = indent, Ordered = ordered });
                }
                sb.Append("<li dir=\"auto\">").Append(Enc(m.Groups[3].Value));
                liOpen = true;
            }
            closePara();
            closeTo(0);
            return sb.ToString();
        }
    }
}

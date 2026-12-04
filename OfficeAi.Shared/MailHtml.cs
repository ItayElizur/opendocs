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

        private static string Enc(string text) => WebUtility.HtmlEncode(text);

        private static bool IsRtlChar(char c) =>
            (c >= '֐' && c <= 'ࣿ') || (c >= 'יִ' && c <= '﷿') || (c >= 'ﹰ' && c <= '﻿');

        /// <summary>First strong character decides: Hebrew/Arabic (incl. presentation forms) = true, any other letter =
        /// false, null if there is none (digits, punctuation, spaces are skipped).</summary>
        public static bool? FirstStrongIsRtl(string text)
        {
            if (text == null) return null;
            foreach (char c in text)
            {
                if (IsRtlChar(c)) return true;
                if (char.IsLetter(c)) return false;
            }
            return null;
        }

        /// <summary>True if any character is Hebrew or Arabic, wherever it sits in the text.</summary>
        public static bool ContainsRtl(string text)
        {
            if (text == null) return false;
            foreach (char c in text) if (IsRtlChar(c)) return true;
            return false;
        }

        public static string ToHtml(string body)
        {
            if (string.IsNullOrEmpty(body)) return "";
            var sb = new StringBuilder();
            var stack = new List<Level>();
            bool para = false, firstInPara = true, liOpen = false;
            // Word's HTML engine ignores dir="auto", so every block gets an explicit dir from its first strong
            // character; a block with none (e.g. "- 5") inherits the previous block's direction.
            bool lastRtl = false;
            var pText = new StringBuilder();   // raw text of the open paragraph, to pick its direction
            var pHtml = new StringBuilder();
            Func<string, string> dirOf = t => { lastRtl = FirstStrongIsRtl(t) ?? lastRtl; return lastRtl ? " dir=\"rtl\"" : " dir=\"ltr\""; };

            Action closeLi = () => { if (liOpen) { sb.Append("</li>"); liOpen = false; } };
            Action closePara = () =>
            {
                if (!para) return;
                sb.Append("<p").Append(dirOf(pText.ToString())).Append('>').Append(pHtml).Append("</p>");
                pText.Clear(); pHtml.Clear(); para = false;
            };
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
                    if (!para) { para = true; firstInPara = true; }
                    if (!firstInPara) pHtml.Append("<br>");
                    pHtml.Append(Enc(text));
                    pText.Append(text).Append(' ');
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
                    sb.Append(ordered ? "<ol" : "<ul").Append(dirOf(m.Groups[3].Value));
                    if (ordered && m.Groups[2].Value != "1") sb.Append(" start=\"" + m.Groups[2].Value + "\"");
                    sb.Append(">");
                    stack.Add(new Level { Indent = indent, Ordered = ordered });
                }
                sb.Append("<li").Append(dirOf(m.Groups[3].Value)).Append('>').Append(Enc(m.Groups[3].Value));
                liOpen = true;
            }
            closePara();
            closeTo(0);
            return sb.ToString();
        }
    }
}

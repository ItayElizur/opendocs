using System;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAi.Shared
{
    // Pure helpers for putting the user's own Outlook default signature (a Word-made .htm file in
    // %APPDATA%\Microsoft\Signatures) into a draft. The file/registry reading lives in OutlookTools.Signature.cs.
    // See MailSignature.cs.md.
    public static class MailSignature
    {
        private static readonly Regex Charset = new Regex(@"charset\s*=\s*[""']?\s*([\w\-]+)", RegexOptions.IgnoreCase);
        private static readonly Regex Body = new Regex(@"<body\b[^>]*>(.*?)</body\s*>", RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex Styles = new Regex(@"<style\b[^>]*>.*?</style\s*>", RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex Comments = new Regex(@"<!--(?!\[if).*?-->", RegexOptions.Singleline);
        private static readonly Regex Src = new Regex(@"(\bsrc\s*=\s*)([""'])(?!(?:[a-z][a-z0-9+.\-]*:|/|#))([^""']*)\2", RegexOptions.IgnoreCase);

        // A registry value such as "New Signature" is UTF-16 bytes, usually with a trailing NUL.
        public static string NameFromRegistry(object value)
        {
            string s = value as string;
            var b = value as byte[];
            if (b != null) s = Encoding.Unicode.GetString(b);
            s = (s ?? "").Trim('\0', ' ');
            return s.Length == 0 ? null : s;
        }

        // The file has no BOM when Word saved it as ANSI; its own meta charset says which.
        public static string Decode(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0) return "";
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            string probe = Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, 4096));
            Match m = Charset.Match(probe);
            if (m.Success)
            {
                try { return Encoding.GetEncoding(m.Groups[1].Value).GetString(bytes); } catch (ArgumentException) { }
            }
            return Encoding.Default.GetString(bytes);
        }

        // The signature as an HTML fragment safe to place inside another message: its style blocks plus the body's
        // inner HTML, with relative image paths made absolute file:/// URLs (Outlook embeds them on send).
        // folder is the Signatures folder. Returns "" when nothing visible is left.
        public static string Fragment(string fileHtml, string folder)
        {
            if (string.IsNullOrWhiteSpace(fileHtml)) return "";
            var sb = new StringBuilder();
            foreach (Match s in Styles.Matches(fileHtml)) sb.Append(s.Value);
            Match b = Body.Match(fileHtml);
            string inner = b.Success ? b.Groups[1].Value : Styles.Replace(fileHtml, "");
            sb.Append(inner.Trim());
            string html = sb.ToString();
            string baseUrl = new Uri(folder.TrimEnd('\\', '/') + "\\").AbsoluteUri;
            html = Src.Replace(html, m => m.Groups[1].Value + m.Groups[2].Value + baseUrl + WebUtility.HtmlDecode(m.Groups[3].Value).Replace("\\", "/") + m.Groups[2].Value);
            return ToText(html).Length == 0 && html.IndexOf("<img", StringComparison.OrdinalIgnoreCase) < 0 ? "" : html;
        }

        // Plain-text form, for items with only a plain Body (appointments, meeting forwards).
        public static string ToText(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";
            string t = Styles.Replace(html, "");
            t = Comments.Replace(t, "");
            t = Regex.Replace(t, @"<head\b.*?</head\s*>", "", RegexOptions.IgnoreCase | RegexOptions.Singleline);
            t = Regex.Replace(t, @"<br\s*/?>|</(p|div|tr|li|h\d)\s*>", "\n", RegexOptions.IgnoreCase);
            t = Regex.Replace(t, @"<[^>]*>", "");
            t = WebUtility.HtmlDecode(t).Replace('\u00A0', ' ').Replace("\r", "");
            t = Regex.Replace(t, @"[ \t]+\n", "\n");
            t = Regex.Replace(t, @"\n{3,}", "\n\n");
            return t.Trim();
        }

        // Order of a new message: the model's text, the user's signature, then the fixed OpenDocs line last (issue #98).
        public static string Combine(string bodyHtml, string signatureFragment, string openDocsHtml)
        {
            var parts = new System.Collections.Generic.List<string>();
            if (!string.IsNullOrEmpty(bodyHtml)) parts.Add(bodyHtml);
            if (!string.IsNullOrEmpty(signatureFragment)) parts.Add(signatureFragment);
            if (!string.IsNullOrEmpty(openDocsHtml)) parts.Add(openDocsHtml);
            return string.Join("<br>", parts);
        }

        // Plain-text counterpart of Combine, with the same blank-line spacing the OpenDocs line already used.
        public static string CombineText(string body, string signatureText, string openDocsText)
        {
            var parts = new System.Collections.Generic.List<string>();
            if (!string.IsNullOrEmpty(body)) parts.Add(body);
            if (!string.IsNullOrEmpty(signatureText)) parts.Add(signatureText);
            if (!string.IsNullOrEmpty(openDocsText)) parts.Add(openDocsText);
            return string.Join("\n\n", parts);
        }
    }
}

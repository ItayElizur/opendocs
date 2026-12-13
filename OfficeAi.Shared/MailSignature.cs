using System;
using System.Collections.Generic;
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
        // Word-made signatures hold each picture twice: as VML for Word (<!--[if gte vml 1]> ... <![endif]-->) and as <img> for
        // everything else (<![if !vml]> ... <![endif]>). Outlook's editor reads the VML and makes a floating shape, where its own
        // signature insertion gives an inline picture, so only the <img> is kept.
        private static readonly Regex VmlBlock = new Regex(@"<!--\[if gte vml 1\]>.*?<!\[endif\]-->", RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex ConditionalMarker = new Regex(@"<!\[(?:if [^\]]*|endif)\]>", RegexOptions.IgnoreCase);
        private static readonly Regex FileSrc = new Regex(@"(\bsrc\s*=\s*)([""'])(file:///[^""']+)\2", RegexOptions.IgnoreCase);
        private static readonly Regex BareDiv = new Regex(@"^<div\s*>\s*$", RegexOptions.IgnoreCase);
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
            string html = ConditionalMarker.Replace(VmlBlock.Replace(sb.ToString(), ""), "");
            string baseUrl = new Uri(folder.TrimEnd('\\', '/') + "\\").AbsoluteUri;
            html = Src.Replace(html, m => m.Groups[1].Value + m.Groups[2].Value + baseUrl + WebUtility.HtmlDecode(m.Groups[3].Value).Replace("\\", "/") + m.Groups[2].Value);
            return ToText(html).Length == 0 && html.IndexOf("<img", StringComparison.OrdinalIgnoreCase) < 0 ? "" : html;
        }

        /// <summary>Replaces every file:/// image source with a cid: reference and lists what to attach: (content id, file path).
        /// A picture left as a path reaches the recipient as a link to a file on the sender's computer; as an inline attachment
        /// it is part of the message. The same file twice gets one id.</summary>
        public static string EmbedImages(string html, List<KeyValuePair<string, string>> images)
        {
            if (string.IsNullOrEmpty(html)) return html ?? "";
            var ids = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            return FileSrc.Replace(html, m =>
            {
                string path;
                try { path = new Uri(WebUtility.HtmlDecode(m.Groups[3].Value)).LocalPath; }
                catch (UriFormatException) { return m.Value; }
                string id;
                if (!ids.TryGetValue(path, out id))
                {
                    id = "opendocs-sig" + (ids.Count + 1) + "@opendocs";
                    ids[path] = id;
                    images.Add(new KeyValuePair<string, string>(id, path));
                }
                return m.Groups[1].Value + m.Groups[2].Value + "cid:" + id + m.Groups[2].Value;
            });
        }

        /// <summary>Puts lineHtml right before the quoted original of a reply or forward body, which is after the signature
        /// Outlook added above it (its _MailAutoSig block), so the OpenDocs line is the last thing the user's own text ends with.
        /// Null when the body has no such signature or the signature is not above the quote: the caller then puts the line
        /// elsewhere.</summary>
        public static string InsertBeforeQuote(string html, string lineHtml)
        {
            if (string.IsNullOrEmpty(html)) return null;
            int sig = AnchorIndex(html, "_MailAutoSig"), quote = AnchorIndex(html, "_MailOriginal");
            if (sig < 0 || quote < 0 || sig > quote) return null;
            int at = html.LastIndexOf("<div", quote, StringComparison.OrdinalIgnoreCase);
            if (at <= sig) return null;
            // Outlook writes the quote as <div><div style=...>: take the outer wrapper with it.
            while (true)
            {
                int prev = html.LastIndexOf("<div", at - 1, StringComparison.OrdinalIgnoreCase);
                if (prev <= sig || !BareDiv.IsMatch(html.Substring(prev, at - prev))) break;
                at = prev;
            }
            return html.Insert(at, lineHtml);
        }

        private static int AnchorIndex(string html, string name)
        {
            Match m = Regex.Match(html, @"name\s*=\s*[""']?" + name, RegexOptions.IgnoreCase);
            return m.Success ? m.Index : -1;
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

        // A new message after Outlook has put its own default signature into it: the model's text goes on top, Outlook's
        // body (its signature) after it, then the OpenDocs line. Null when that body holds no text, so there is no
        // signature to keep and the caller builds the message from the signature file instead.
        public static string AroundNative(string html, string bodyHtml, string openDocsHtml)
        {
            if (string.IsNullOrEmpty(html)) return null;
            Match open = Regex.Match(html, @"<body[^>]*>", RegexOptions.IgnoreCase);
            int close = html.LastIndexOf("</body>", StringComparison.OrdinalIgnoreCase);
            if (!open.Success || close < open.Index + open.Length) return null;
            int start = open.Index + open.Length;
            string inner = html.Substring(start, close - start);
            string text = Regex.Replace(Regex.Replace(inner, @"<style.*?</style>|<[^>]*>", "", RegexOptions.Singleline | RegexOptions.IgnoreCase), @"&nbsp;|\s", "", RegexOptions.IgnoreCase);
            if (text.Length == 0) return null;
            return html.Substring(0, start) + bodyHtml + "<br>" + inner + openDocsHtml + html.Substring(close);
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

using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class MailSignatureTests
    {
        const string File = "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"><style><!-- p.MsoNormal{margin:0} --></style></head><body><p class=MsoNormal>Itay<br>Dev</p><img src=\"Sig_files/image001.png\"></body></html>";

        const string Native = "<html><head><style>p{margin:0}</style></head><body lang=EN-US><p class=MsoNormal><o:p>&nbsp;</o:p></p><p class=MsoNormal>Itay<br>Dev</p></body></html>";

        [Fact] public void AroundNativePutsTextFirstAndTheOpenDocsLineLast()
        {
            string r = MailSignature.AroundNative(Native, "<p>Hi</p>", "<i>OD</i>");
            Assert.True(r.IndexOf("<p>Hi</p>") < r.IndexOf("Itay") && r.IndexOf("Itay") < r.IndexOf("<i>OD</i>"));
            Assert.StartsWith("<html><head><style>p{margin:0}</style></head><body lang=EN-US><p>Hi</p>", r);
            Assert.EndsWith("<i>OD</i></body></html>", r);
        }

        [Fact] public void AroundNativeIsNullWhenOutlookAddedNoSignature()
        {
            Assert.Null(MailSignature.AroundNative("<html><head><style>p{margin:0}</style></head><body><p class=MsoNormal><o:p>&nbsp;</o:p></p></body></html>", "<p>Hi</p>", "OD"));
            Assert.Null(MailSignature.AroundNative("", "<p>Hi</p>", "OD"));
            Assert.Null(MailSignature.AroundNative("no body tag", "<p>Hi</p>", "OD"));
        }

        [Fact] public void FragmentKeepsStyleAndBodyOnly()
        {
            string f = MailSignature.Fragment(File, @"C:\Users\x\Signatures");
            Assert.Contains("<style>", f);
            Assert.Contains("<p class=MsoNormal>Itay<br>Dev</p>", f);
            Assert.DoesNotContain("<html", f);
            Assert.DoesNotContain("<body", f);
        }

        [Fact] public void FragmentMakesImagesAbsolute()
        {
            string f = MailSignature.Fragment(File, @"C:\Users\x\Signatures");
            Assert.Contains("src=\"file:///C:/Users/x/Signatures/Sig_files/image001.png\"", f);
        }

        [Fact] public void FragmentLeavesAbsoluteImagesAlone() =>
            Assert.Contains("src=\"https://a/b.png\"", MailSignature.Fragment("<body><img src=\"https://a/b.png\"></body>", @"C:\S"));

        [Fact] public void EmptySignatureIsEmpty()
        {
            Assert.Equal("", MailSignature.Fragment("", @"C:\S"));
            Assert.Equal("", MailSignature.Fragment("<html><body><p class=MsoNormal>&nbsp;</p></body></html>", @"C:\S"));
        }

        [Fact] public void ToTextBreaksLinesAndDropsStyle() =>
            Assert.Equal("Itay\nDev", MailSignature.ToText(MailSignature.Fragment(File, @"C:\S").Replace("<img src=\"file:///C:/S/Sig_files/image001.png\">", "")));

        [Fact] public void CombineKeepsOpenDocsLast()
        {
            Assert.Equal("a<br>SIG<br>OD", MailSignature.Combine("a", "SIG", "OD"));
            Assert.Equal("SIG<br>OD", MailSignature.Combine("", "SIG", "OD"));
            Assert.Equal("a<br>OD", MailSignature.Combine("a", "", "OD"));
            Assert.Equal("a\n\nSIG\n\nOD", MailSignature.CombineText("a", "SIG", "OD"));
        }

        [Fact] public void DecodeHonoursBomAndCharset()
        {
            Assert.Equal("שלום", MailSignature.Decode(Concat(new byte[] { 0xEF, 0xBB, 0xBF }, Encoding.UTF8.GetBytes("שלום"))));
            Assert.Equal("שלום", MailSignature.Decode(Encoding.GetEncoding(1255).GetBytes("<meta charset=windows-1255>שלום")).Replace("<meta charset=windows-1255>", ""));
        }

        [Fact] public void RegistryNameIsUtf16WithoutNul()
        {
            Assert.Equal("Work", MailSignature.NameFromRegistry(Encoding.Unicode.GetBytes("Work\0")));
            Assert.Null(MailSignature.NameFromRegistry(new byte[] { 0, 0 }));
            Assert.Equal("A", MailSignature.NameFromRegistry("A"));
        }

        static byte[] Concat(byte[] a, byte[] b) { var r = new byte[a.Length + b.Length]; a.CopyTo(r, 0); b.CopyTo(r, a.Length); return r; }

        // ---- the VML copy of a picture, embedded images, where the OpenDocs line goes in a reply ----

        const string VmlSig = "<html><body><p>Hi</p>" +
            "<!--[if gte vml 1]><v:shape id=\"P1\" style=\"width:166pt\"><v:imagedata src=\"Sig_files/image001.png\" o:title=\"\"/></v:shape><![endif]-->" +
            "<![if !vml]><img width=222 height=306 src=\"Sig_files/image001.png\"><![endif]></body></html>";

        [Fact] public void FragmentDropsTheVmlCopyOfAPictureAndKeepsTheImg()
        {
            string f = MailSignature.Fragment(VmlSig, @"C:\S");
            Assert.DoesNotContain("v:shape", f);
            Assert.DoesNotContain("v:imagedata", f);
            Assert.DoesNotContain("<![", f);
            Assert.Single(Regex.Matches(f, "<img"));
            Assert.Contains("src=\"file:///C:/S/Sig_files/image001.png\"", f);
        }

        [Fact] public void EmbedImagesTurnsFilePathsIntoCidsAndListsTheFiles()
        {
            var images = new List<KeyValuePair<string, string>>();
            string html = MailSignature.EmbedImages("<img src=\"file:///C:/My%20Sigs/a.png\"><img src='file:///C:/My%20Sigs/a.png'><img src=\"https://x/y.png\"><img src=\"cid:keep\">", images);
            Assert.Single(images);                                   // the same file twice: one attachment
            Assert.Equal(@"C:\My Sigs\a.png", images[0].Value);
            Assert.Equal(2, Regex.Matches(html, "src=[\"']cid:" + Regex.Escape(images[0].Key)).Count);
            Assert.Contains("src=\"https://x/y.png\"", html);
            Assert.Contains("src=\"cid:keep\"", html);
            Assert.DoesNotContain("file:", html);
        }

        [Fact] public void EmbedImagesWithNothingToEmbedChangesNothing()
        {
            var images = new List<KeyValuePair<string, string>>();
            Assert.Equal("<p>x</p>", MailSignature.EmbedImages("<p>x</p>", images));
            Assert.Empty(images);
            Assert.Equal("", MailSignature.EmbedImages(null, images));
        }

        // The shape of a real Outlook reply (checked live): the signature in its own div above the quoted original.
        const string Reply = "<body><div class=WordSection1><p class=MsoNormal><o:p>&nbsp;</o:p></p><p class=MsoNormal><o:p>&nbsp;</o:p></p>" +
            "<div><p class=MsoNormal><a name=\"_MailAutoSig\"><i>SIGNATURE<img src=\"cid:x\"></i></a></p></div><span></span><p class=MsoNormal><o:p>&nbsp;</o:p></p>" +
            "<div><div style='border:none;border-top:solid #E1E1E1 1.0pt'><p class=MsoNormal><a name=\"_MailOriginal\"><b>From:</b></a> someone</p></div></div><p>quoted text</p></div></body>";

        [Fact] public void TheLineGoesAfterTheSignatureAndBeforeTheQuote()
        {
            string html = MailSignature.InsertBeforeQuote(Reply, "<p>LINE</p>");
            int sig = html.IndexOf("SIGNATURE"), line = html.IndexOf("<p>LINE</p>"), quote = html.IndexOf("_MailOriginal");
            Assert.True(sig < line && line < quote);
            Assert.Equal(Reply.Replace("<div><div style", "<p>LINE</p><div><div style"), html); // before the quote's outer wrapper, nothing else moved
        }

        [Fact] public void NoSignatureNoPlacement() =>
            Assert.Null(MailSignature.InsertBeforeQuote(Reply.Replace("_MailAutoSig", "other"), "<p>LINE</p>"));

        [Fact] public void NoQuoteNoPlacement() =>
            Assert.Null(MailSignature.InsertBeforeQuote(Reply.Replace("_MailOriginal", "other"), "<p>LINE</p>"));

        [Fact] public void ASignatureBelowTheQuoteIsNotPlaced()
        {
            string html = "<body><div><div style='x'><p><a name=\"_MailOriginal\">q</a></p></div></div><div><p><a name=\"_MailAutoSig\">s</a></p></div></body>";
            Assert.Null(MailSignature.InsertBeforeQuote(html, "<p>LINE</p>"));
        }

        [Fact] public void AQuoteWithoutAnOuterWrapperStillGetsTheLineBeforeIt()
        {
            string html = "<body><div><p><a name=\"_MailAutoSig\">s</a></p></div><div style='x'><p><a name=\"_MailOriginal\">q</a></p></div></body>";
            string placed = MailSignature.InsertBeforeQuote(html, "<p>LINE</p>");
            Assert.True(placed.IndexOf("<p>LINE</p>") > placed.IndexOf("_MailAutoSig") && placed.IndexOf("<p>LINE</p>") < placed.IndexOf("_MailOriginal"));
        }
    }
}

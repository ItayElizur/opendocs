using System.Text;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class MailSignatureTests
    {
        const string File = "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"><style><!-- p.MsoNormal{margin:0} --></style></head><body><p class=MsoNormal>Itay<br>Dev</p><img src=\"Sig_files/image001.png\"></body></html>";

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
    }
}

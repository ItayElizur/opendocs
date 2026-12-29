using System;
using System.IO;
using OfficeAi.Shared;
using Xunit;

public class ExportedImageTests
{
    [Fact]
    public void FlatOpcMedia_ReturnsTheBinaryMediaPartsOnly()
    {
        string b64 = Convert.ToBase64String(new byte[] { 1, 2, 3, 4 });
        string xml = "<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\">"
            + "<pkg:part pkg:name=\"/word/document.xml\"><pkg:xmlData><x/></pkg:xmlData></pkg:part>"
            + "<pkg:part pkg:name=\"/word/media/image1.png\" pkg:contentType=\"image/png\" pkg:compression=\"store\"><pkg:binaryData>" + b64.Substring(0, 4) + "\r\n" + b64.Substring(4) + "</pkg:binaryData></pkg:part></pkg:package>";
        var media = ExportedImage.FlatOpcMedia(xml);
        Assert.Single(media);
        Assert.Equal("/word/media/image1.png", media[0].Key);
        Assert.Equal(new byte[] { 1, 2, 3, 4 }, media[0].Value);
    }

    [Fact]
    public void NewPath_KeepsAnImageExtensionAddsTheDefaultAndNeverReusesAName()
    {
        string a = ExportedImage.NewPath("Word", "My Logo.JPG", "image", ".png");
        Assert.EndsWith(".jpg", a);
        string b = ExportedImage.NewPath("Word", "evil.exe", "image", ".png");
        Assert.EndsWith(".png", b);
        Assert.StartsWith(ExportedImage.StagingFolder("Word"), b);
        File.WriteAllBytes(b, new byte[1]);
        try
        {
            string c = ExportedImage.NewPath("Word", "evil.exe", "image", ".png");
            Assert.NotEqual(b, c);
            Assert.EndsWith("-2.png", c);
        }
        finally { File.Delete(b); }
    }
}

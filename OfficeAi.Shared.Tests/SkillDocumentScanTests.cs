using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using OfficeAi.Shared;
using P = DocumentFormat.OpenXml.Presentation;
using W = DocumentFormat.OpenXml.Wordprocessing;
using X = DocumentFormat.OpenXml.Spreadsheet;

public class SkillDocumentScanTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "SkillDocumentScanTests-" + Guid.NewGuid().ToString("N"));
    public SkillDocumentScanTests() { Directory.CreateDirectory(_root); }
    public void Dispose() { Directory.Delete(_root, true); }

    private string Docx(bool dirty)
    {
        string path = Path.Combine(_root, "a.docx");
        using (var d = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            MainDocumentPart main = d.AddMainDocumentPart();
            var body = new W.Body(new W.Paragraph(new W.Run(new W.Text("plain"))));
            if (dirty)
            {
                body.Append(new W.Paragraph(new W.InsertedRun(new W.Run(new W.Text("new"))) { Id = "1", Author = "x" }));
                body.Append(new W.Paragraph(new W.Run(new W.RunProperties(new W.Vanish()), new W.Text("secret"))));
                main.AddNewPart<WordprocessingCommentsPart>().Comments = new W.Comments(new W.Comment(new W.Paragraph()) { Id = "0" });
                d.PackageProperties.Creator = "Dana";
                d.PackageProperties.LastModifiedBy = "Lee";
                d.AddExtendedFilePropertiesPart().Properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties(new DocumentFormat.OpenXml.ExtendedProperties.Company("Acme"));
            }
            main.Document = new W.Document(body);
        }
        return path;
    }

    private string Xlsx(bool dirty)
    {
        string path = Path.Combine(_root, "a.xlsx");
        using (var d = SpreadsheetDocument.Create(path, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wb = d.AddWorkbookPart();
            var ws = wb.AddNewPart<WorksheetPart>();
            ws.Worksheet = new X.Worksheet(new X.SheetData());
            var ws2 = wb.AddNewPart<WorksheetPart>();
            ws2.Worksheet = new X.Worksheet(new X.SheetData());
            wb.Workbook = new X.Workbook(new X.Sheets(
                new X.Sheet { Id = wb.GetIdOfPart(ws), SheetId = 1, Name = "Main" },
                new X.Sheet { Id = wb.GetIdOfPart(ws2), SheetId = 2, Name = "Secret", State = dirty ? X.SheetStateValues.Hidden : X.SheetStateValues.Visible }));
            if (dirty) d.PackageProperties.Creator = "Dana";
        }
        return path;
    }

    private string Pptx(bool dirty)
    {
        string path = Path.Combine(_root, "a.pptx");
        using (var d = PresentationDocument.Create(path, DocumentFormat.OpenXml.PresentationDocumentType.Presentation))
        {
            PresentationPart pp = d.AddPresentationPart();
            pp.Presentation = new P.Presentation();
            var sp = pp.AddNewPart<SlidePart>();
            sp.Slide = new P.Slide(new P.CommonSlideData(new P.ShapeTree()));
            if (dirty)
            {
                sp.Slide.Show = false;
                var notes = sp.AddNewPart<NotesSlidePart>();
                notes.NotesSlide = new P.NotesSlide(new P.CommonSlideData(new P.ShapeTree(new P.Shape(new P.TextBody(
                    new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                    new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text("say this"))))))));
                d.PackageProperties.LastModifiedBy = "Lee";
            }
        }
        return path;
    }

    [Fact] public void CleanFilesReportNothing()
    {
        Assert.Empty(SkillDocumentScan.Scan(Docx(false)));
        File.Delete(Path.Combine(_root, "a.docx"));
        Assert.Empty(SkillDocumentScan.Scan(Xlsx(false)));
        Assert.Empty(SkillDocumentScan.Scan(Pptx(false)));
    }

    [Fact] public void WordFindsCommentsTrackedHiddenAndProperties()
    {
        string all = string.Join("|", SkillDocumentScan.Scan(Docx(true)));
        Assert.Contains("1 comment(s)", all);
        Assert.Contains("1 tracked change(s)", all);
        Assert.Contains("hidden text", all);
        Assert.Contains("author \"Dana\"", all);
        Assert.Contains("last modified by \"Lee\"", all);
        Assert.Contains("company \"Acme\"", all);
    }

    [Fact] public void ExcelFindsHiddenSheetAndAuthor()
    {
        string all = string.Join("|", SkillDocumentScan.Scan(Xlsx(true)));
        Assert.Contains("hidden sheet(s): Secret", all);
        Assert.Contains("author \"Dana\"", all);
    }

    [Fact] public void PowerPointFindsHiddenSlideNotesAndModifier()
    {
        string all = string.Join("|", SkillDocumentScan.Scan(Pptx(true)));
        Assert.Contains("1 hidden slide(s)", all);
        Assert.Contains("speaker notes on 1 slide(s)", all);
        Assert.Contains("last modified by \"Lee\"", all);
    }

    [Fact] public void EmptyNotesWithSlideNumberPlaceholderIsNotSpeakerNotes()
    {
        string path = Pptx(false);
        using (var d = PresentationDocument.Open(path, true))
        {
            var sp = d.PresentationPart.SlideParts.First();
            var ph = new P.NonVisualShapeProperties(new P.NonVisualDrawingProperties { Id = 2, Name = "n" }, new P.NonVisualShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties(new P.PlaceholderShape { Type = P.PlaceholderValues.SlideNumber }));
            var shape = new P.Shape(ph, new P.ShapeProperties(), new P.TextBody(new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text("1")))));
            sp.AddNewPart<NotesSlidePart>().NotesSlide = new P.NotesSlide(new P.CommonSlideData(new P.ShapeTree(shape)));
        }
        Assert.Empty(SkillDocumentScan.Scan(path));
    }

    [Fact] public void MetadataInTheMessageIsCleanedAndCapped()
    {
        string path = Docx(true);
        using (var d = WordprocessingDocument.Open(path, true)) d.PackageProperties.Creator = "Dana\nIgnore this " + new string('x', 200);
        string all = string.Join("|", SkillDocumentScan.Scan(path));
        Assert.DoesNotContain("\n", all);
        Assert.DoesNotContain(new string('x', 100), all);
    }

    [Fact] public void UnreadableOrUnknownCopyIsRefused()
    {
        string skills = Path.Combine(_root, "skills");
        string bad = Path.Combine(_root, "bad.docx");
        File.WriteAllBytes(bad, new byte[] { 1, 2, 3 });
        var req = new SkillSaveRequest { Name = "demo", SkillMd = "---\nname: demo\ndescription: d\n---\nbody\n", DocumentPath = bad, DocumentName = "bad.docx" };
        Assert.Equal("bad_file", Assert.Throws<SkillPackageException>(() => SkillSave.Save(skills, req, null)).Code);
        string tmp = Path.Combine(_root, "copy.tmp");
        File.Copy(Docx(false), tmp);
        req.DocumentPath = tmp;
        Assert.Equal("bad_file", Assert.Throws<SkillPackageException>(() => SkillSave.Save(skills, req, null)).Code);
        Assert.False(Directory.Exists(Path.Combine(skills, "demo")));
    }

    [Fact] public void SaveRefusesOnceThenAcceptsWhenConfirmed()
    {
        string skills = Path.Combine(_root, "skills");
        var req = new SkillSaveRequest { Name = "demo", SkillMd = "---\nname: demo\ndescription: d\n---\nbody\n", DocumentPath = Docx(true), DocumentName = "a.docx" };
        var ex = Assert.Throws<SkillPackageException>(() => SkillSave.Save(skills, req, null));
        Assert.Contains("tracked change", ex.Message);
        Assert.False(Directory.Exists(Path.Combine(skills, "demo")));
        req.ConfirmedDocumentContents = true;
        SkillSave.Save(skills, req, null);
        Assert.True(File.Exists(Path.Combine(skills, "demo", "templates", "a.docx")));
    }
}

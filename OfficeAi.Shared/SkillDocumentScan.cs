using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;
using W = DocumentFormat.OpenXml.Wordprocessing;
using X = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeAi.Shared
{
    /// <summary>
    /// save_skill with includeOpenDocument: lists what a copied .docx/.xlsx/.pptx still holds that the user may not want to
    /// share (comments, tracked changes, hidden text/sheets/slides, speaker notes, author/last-modified-by/company).
    /// Read-only, COM-free; the file is opened read-only and nothing in it is run.
    /// </summary>
    public static class SkillDocumentScan
    {
        /// <returns>One short line per kind of content found; empty when the copy is clean.</returns>
        public static List<string> Scan(string path)
        {
            var found = new List<string>();
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".docx": using (var d = WordprocessingDocument.Open(path, false)) { ScanWord(d, found); ScanProps(d, found); } break;
                case ".xlsx": using (var d = SpreadsheetDocument.Open(path, false)) { ScanExcel(d, found); ScanProps(d, found); } break;
                case ".pptx": using (var d = PresentationDocument.Open(path, false)) { ScanPowerPoint(d, found); ScanProps(d, found); } break;
            }
            return found;
        }

        private static void ScanWord(WordprocessingDocument d, List<string> found)
        {
            MainDocumentPart main = d.MainDocumentPart;
            if (main == null) return;
            int comments = main.WordprocessingCommentsPart?.Comments?.Elements<W.Comment>().Count() ?? 0;
            if (comments > 0) found.Add(comments + " comment(s)");
            var roots = new List<OpenXmlElement> { main.Document };
            roots.AddRange(main.HeaderParts.Select(p => (OpenXmlElement)p.Header));
            roots.AddRange(main.FooterParts.Select(p => (OpenXmlElement)p.Footer));
            int tracked = 0, hidden = 0;
            foreach (OpenXmlElement root in roots.Where(r => r != null))
            {
                tracked += root.Descendants<W.InsertedRun>().Count() + root.Descendants<W.DeletedRun>().Count()
                    + root.Descendants<W.MoveFromRun>().Count() + root.Descendants<W.MoveToRun>().Count()
                    + root.Descendants<W.RunPropertiesChange>().Count() + root.Descendants<W.ParagraphPropertiesChange>().Count();
                hidden += root.Descendants<W.Vanish>().Count(v => v.Val == null || v.Val.Value);
            }
            if (tracked > 0) found.Add(tracked + " tracked change(s)");
            if (hidden > 0) found.Add("hidden text (" + hidden + " place(s))");
        }

        private static void ScanExcel(SpreadsheetDocument d, List<string> found)
        {
            WorkbookPart wb = d.WorkbookPart;
            if (wb == null) return;
            var hiddenSheets = wb.Workbook.Descendants<X.Sheet>().Where(s => s.State != null && s.State.Value != X.SheetStateValues.Visible).Select(s => s.Name?.Value).ToList();
            if (hiddenSheets.Count > 0) found.Add("hidden sheet(s): " + string.Join(", ", hiddenSheets));
            int comments = 0;
            foreach (WorksheetPart ws in wb.WorksheetParts)
            {
                comments += ws.WorksheetCommentsPart?.Comments?.Descendants<X.Comment>().Count() ?? 0;
                comments += ws.GetPartsOfType<WorksheetThreadedCommentsPart>().Count();
            }
            if (comments > 0) found.Add(comments + " comment(s)");
        }

        private static void ScanPowerPoint(PresentationDocument d, List<string> found)
        {
            PresentationPart pp = d.PresentationPart;
            if (pp == null) return;
            int hidden = 0, notes = 0, comments = 0;
            foreach (SlidePart sp in pp.SlideParts)
            {
                if (sp.Slide?.Show != null && !sp.Slide.Show.Value) hidden++;
                string noteText = sp.NotesSlidePart?.NotesSlide?.InnerText;
                if (!string.IsNullOrWhiteSpace(noteText)) notes++;
                comments += sp.SlideCommentsPart?.CommentList?.Elements<P.Comment>().Count() ?? 0;
            }
            if (hidden > 0) found.Add(hidden + " hidden slide(s)");
            if (notes > 0) found.Add("speaker notes on " + notes + " slide(s)");
            if (comments > 0) found.Add(comments + " comment(s)");
        }

        private static void ScanProps(OpenXmlPackage d, List<string> found)
        {
            var p = d.PackageProperties;
            var props = new List<string>();
            if (!string.IsNullOrWhiteSpace(p.Creator)) props.Add("author \"" + p.Creator + "\"");
            if (!string.IsNullOrWhiteSpace(p.LastModifiedBy)) props.Add("last modified by \"" + p.LastModifiedBy + "\"");
            string company = d.GetPartsOfType<ExtendedFilePropertiesPart>().FirstOrDefault()?.Properties?.Company?.Text;
            if (!string.IsNullOrWhiteSpace(company)) props.Add("company \"" + company + "\"");
            if (props.Count > 0) found.Add("document properties: " + string.Join(", ", props));
        }
    }
}

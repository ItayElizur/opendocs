using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    // Real COM tool execution against the live Word document, called from the
    // WebView2-hosted AgentLoop via the JSON WebMessage bridge.
    public static partial class WordTools
    {
        // Same local-file-only rule as every picture tool (PathGuard): a network path would make Windows connect
        // to that server, and a missing file makes AddPicture throw a bare COMException.
        private static string ValidateLocalImagePath(string path, string tool = "add_image")
        {
            string error = PathGuard.LocalFileError(path);
            if (error != null) throw new ArgumentException(tool + ": " + error);
            return path.Trim();
        }

        // export_image: an inline picture of the open document written to a file (OfficeAi.Shared/ExportedImage.cs) whose path the model can pass on,
        // for example in save_skill's images. The picture's own bytes come from the Range's flat OPC (WordOpenXML), so the original format is kept.
        // NOT VERIFIED AGAINST LIVE WORD through the add-in; a floating picture is not supported (its anchor paragraph's XML can hold other pictures).
        private static ToolResult ExportImage(JsonElement input)
        {
            const string tool = "export_image";
            int index = ToolArgs.OptionalInt(input, "imageIndex", -1);
            Word.Document doc = ActiveDoc;
            int count = doc.InlineShapes.Count;
            if (index < 0 || index >= count)
                return new ToolResult { Output = tool + ": imageIndex must be 0 to " + (count - 1) + " (the document has " + count + " inline picture(s); a floating picture cannot be exported).", IsError = true, Summary = tool };
            string xml = doc.InlineShapes[index + 1].Range.WordOpenXML;
            var media = ExportedImage.FlatOpcMedia(xml);
            if (media.Count == 0)
                return new ToolResult { Output = tool + ": inline shape " + index + " holds no embedded picture (a linked picture, chart or object cannot be exported).", IsError = true, Summary = tool };
            string ext = System.IO.Path.GetExtension(media[0].Key).ToLowerInvariant();
            if (!SkillSave.ImageExtensions.Contains(ext))
                return new ToolResult { Output = tool + ": the picture is stored as " + ext + "; only " + string.Join(", ", SkillSave.ImageExtensions) + " can be exported.", IsError = true, Summary = tool };
            if (media[0].Value.Length > SkillSave.MaxImageBytes)
                return new ToolResult { Output = tool + ": the picture is " + media[0].Value.Length / 1024 + " KB; at most " + SkillSave.MaxImageBytes / 1024 / 1024 + " MB.", IsError = true, Summary = tool };
            string path = ExportedImage.NewPath("WordAiAddIn", OptStr(input, "name"), "word-image-" + index, ext);
            System.IO.File.WriteAllBytes(path, media[0].Value);
            return new ToolResult { Output = "Saved inline picture " + index + " (" + media[0].Value.Length / 1024 + " KB) as " + path + ". Pass this path to save_skill (images) to keep it in a skill.", Summary = tool };
        }

        private static ToolResult AddImage(JsonElement input)
        {
            string path = ValidateLocalImagePath(input.GetProperty("path").GetString());
            bool floating = input.TryGetProperty("floating", out var flEl) && flEl.ValueKind == JsonValueKind.True;
            string alignArg = input.TryGetProperty("align", out var alEl) && alEl.ValueKind == JsonValueKind.String ? alEl.GetString() : null;
            Word.WdParagraphAlignment alignment = ImageAlignment(alignArg, "add_image");
            if (floating && alignArg != null) throw new ArgumentException("add_image: align applies to inline images only.");
            int afterBlockIndex = input.TryGetProperty("afterBlockIndex", out var abEl) && abEl.ValueKind == JsonValueKind.Number
                ? abEl.GetInt32() : int.MinValue; // sentinel: append at end (-1 already means "start of document" in this file's convention)

            Word.Document doc = ActiveDoc;
            Word.Range at;
            if (afterBlockIndex == int.MinValue)
            {
                at = doc.Content;
                at.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            }
            else
            {
                at = RangeAfterBlock(afterBlockIndex);
            }

            float? widthPoints = input.TryGetProperty("widthPoints", out var wEl) && wEl.ValueKind == JsonValueKind.Number ? (float?)wEl.GetDouble() : null;
            float? heightPoints = input.TryGetProperty("heightPoints", out var hEl) && hEl.ValueKind == JsonValueKind.Number ? (float?)hEl.GetDouble() : null;
            string altText = input.TryGetProperty("altText", out var altEl) && altEl.ValueKind == JsonValueKind.String ? altEl.GetString() : null;

            float finalWidth, finalHeight;
            string addressability;

            if (floating)
            {
                double left = at.get_Information(Word.WdInformation.wdHorizontalPositionRelativeToPage);
                double top = at.get_Information(Word.WdInformation.wdVerticalPositionRelativeToPage);
                Word.Shape shape = doc.Shapes.AddPicture(path, Microsoft.Office.Core.MsoTriState.msoFalse, Microsoft.Office.Core.MsoTriState.msoTrue,
                    (float)left, (float)top, -1, -1);
                float naturalW = shape.Width, naturalH = shape.Height;
                GeometryUtil.ResolveImageSize(naturalW, naturalH, widthPoints, heightPoints, out finalWidth, out finalHeight);
                shape.Width = finalWidth;
                shape.Height = finalHeight;
                if (altText != null) shape.AlternativeText = altText;
                addressability = "not addressable by apply_commands/updateImageProperties (floating)";
            }
            else
            {
                Word.InlineShape shape = doc.InlineShapes.AddPicture(path, LinkToFile: false, SaveWithDocument: true, Range: at);
                float naturalW = shape.Width, naturalH = shape.Height;
                GeometryUtil.ResolveImageSize(naturalW, naturalH, widthPoints, heightPoints, out finalWidth, out finalHeight);
                shape.Width = finalWidth;
                shape.Height = finalHeight;
                if (altText != null) shape.AlternativeText = altText;
                if (alignArg != null)
                {
                    // In a right-to-left paragraph (a Hebrew document's header) left and right swap: "left" drew on the right (seen live). The image paragraph holds only the picture, so make it left-to-right and left means left.
                    shape.Range.ParagraphFormat.ReadingOrder = Word.WdReadingOrder.wdReadingOrderLtr;
                    shape.Range.ParagraphFormat.Alignment = alignment;
                }
                // InlineShapes is ordered by document position, not insertion time -
                // find the real index by position instead of assuming Count-1.
                int newIndex = -1;
                int shapeStart = shape.Range.Start;
                for (int idx = 0; idx < doc.InlineShapes.Count; idx++)
                {
                    if (doc.InlineShapes[idx + 1].Range.Start == shapeStart) { newIndex = idx; break; }
                }
                addressability = newIndex >= 0
                    ? $"addressable via apply_commands/updateImageProperties at imageIndex {newIndex}"
                    : "inserted, but its index could not be resolved";
            }

            return new ToolResult
            {
                Output = $"Image inserted from '{path}' ({finalWidth:0}x{finalHeight:0}pt) - {addressability}.",
                Mutated = true,
                Summary = "add_image",
            };
        }

    }
}


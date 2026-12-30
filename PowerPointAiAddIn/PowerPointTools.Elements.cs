using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using OfficeAi.Shared;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        // A shape reference resolved from a tool's slideIndex + shapeIndex.
        // shapeIndex is normally a 0-based number (a top-level shape on the
        // slide). It may also be a dotted-path STRING like "3.1.0" - shape 3 on
        // the slide, its child 1 (a group), that group's child 0 - to address a
        // shape nested inside one or more groups. read_slide (view=group) prints these paths.
        private struct ShapeRef
        {
            public PowerPoint.Shape Shape;
            public bool IsNested;   // true when the path descended into a group
            public string Path;     // normalized dotted path, for messages
            public int TopIndex;    // 0-based index of the top-level ancestor
        }

        private static int[] ParseShapePath(JsonElement shapeIndexEl)
        {
            if (shapeIndexEl.ValueKind == JsonValueKind.Number)
                return new[] { shapeIndexEl.GetInt32() };
            if (shapeIndexEl.ValueKind == JsonValueKind.String)
            {
                string raw = shapeIndexEl.GetString() ?? "";
                string[] parts = raw.Split('.');
                var path = new int[parts.Length];
                for (int i = 0; i < parts.Length; i++)
                {
                    if (!int.TryParse(parts[i].Trim(), out path[i]) || path[i] < 0)
                        throw new ArgumentException("shapeIndex '" + raw + "' is not valid - use a 0-based number, or a dotted path like \"3.1.0\" for a shape inside a group.");
                }
                return path;
            }
            throw new ArgumentException("shapeIndex must be a 0-based number, or a dotted path string like \"3.1.0\" for a shape inside a group.");
        }

        private static ShapeRef ResolveShapeRef(JsonElement input)
        {
            int slideIndex = input.GetProperty("slideIndex").GetInt32();
            int[] path = ParseShapePath(input.GetProperty("shapeIndex"));
            PowerPoint.Slide slide = ResolveSlide(input);

            PowerPoint.Shape shape = slide.Shapes[path[0] + 1];
            for (int i = 1; i < path.Length; i++)
            {
                if (shape.Type != Microsoft.Office.Core.MsoShapeType.msoGroup)
                    throw new ArgumentException("shapeIndex path '" + string.Join(".", path) + "' - the shape at ." +
                                                string.Join(".", path.Take(i)) + " is not a group, so it has no children.");
                shape = shape.GroupItems[path[i] + 1];
            }
            return new ShapeRef { Shape = shape, IsNested = path.Length > 1, Path = string.Join(".", path), TopIndex = path[0] };
        }

        private static PowerPoint.Shape ResolveShape(JsonElement input)
        {
            return ResolveShapeRef(input).Shape;
        }

        // For tools whose behavior is undefined or confusing on a shape nested
        // inside a group (positional/structural edits): resolve, but refuse a
        // path target with a message that tells the model how to proceed.
        private static PowerPoint.Shape ResolveTopLevelShape(JsonElement input, string toolName)
        {
            ShapeRef r = ResolveShapeRef(input);
            if (r.IsNested)
                throw new ArgumentException(toolName + ": shape " + r.Path + " is inside a group. Call group_element with action:\"ungroup\" on shapeIndex " +
                                            r.TopIndex + " first, then address the promoted shape by its new top-level index.");
            return r.Shape;
        }

        private static PowerPoint.Slide ShapeSlide(PowerPoint.Shape shape)
        {
            try { return shape.Parent as PowerPoint.Slide; } catch { return null; }
        }

        // Shared by ApplyOptionalName below and DuplicateElement/CopyOrMoveElement
        // (PowerPointTools.CrossSlide.cs) - disambiguates `desired` against every
        // OTHER shape's current Name with a numeric suffix ("Rectangle 5" ->
        // "Rectangle 5 2"), the same convention read_slide keys its
        // output on. siblingShapes defaults to resolving from the shape's own
        // slide; pass it explicitly for a Slide Master/layout shape, whose parent
        // is never a PowerPoint.Slide. See PowerPointTools.Elements.cs.md for why
        // this is one method with a defaultable parameter, not two overloads.
        private static string MakeUniqueNameOnSlide(PowerPoint.Shape shape, string desired, PowerPoint.Shapes siblingShapes = null)
        {
            if (siblingShapes == null)
            {
                PowerPoint.Slide slide = ShapeSlide(shape);
                siblingShapes = slide != null ? slide.Shapes : null;
            }

            string unique = desired;
            if (siblingShapes != null)
            {
                var taken = new HashSet<string>();
                foreach (PowerPoint.Shape s in siblingShapes)
                    if (s.Id != shape.Id) taken.Add(s.Name);
                int suffix = 2;
                while (taken.Contains(unique)) unique = desired + " " + suffix++;
            }
            return unique;
        }

        // Optional model-chosen shape name. PowerPoint permits duplicate names,
        // but read_slide keys its output on the name, so a collision
        // among the sibling shapes is disambiguated with a numeric suffix.
        // Returns the name actually applied, or null when none was requested.
        private static string ApplyOptionalName(PowerPoint.Shape shape, JsonElement input, PowerPoint.Shapes siblingShapes = null)
        {
            if (!input.TryGetProperty("name", out var nameEl) || nameEl.ValueKind != JsonValueKind.String)
                return null;
            string desired = (nameEl.GetString() ?? "").Trim();
            if (desired.Length == 0) return null;
            if (desired.Length > 120) desired = desired.Substring(0, 120);

            string unique = MakeUniqueNameOnSlide(shape, desired, siblingShapes);
            shape.Name = unique;
            return unique;
        }

        private static string ShapeKindLabel(PowerPoint.Shape shape)
        {
            try
            {
                switch (shape.Type)
                {
                    case Microsoft.Office.Core.MsoShapeType.msoGroup: return "group";
                    case Microsoft.Office.Core.MsoShapeType.msoTextBox: return "text box";
                    case Microsoft.Office.Core.MsoShapeType.msoPicture: return "picture";
                    case Microsoft.Office.Core.MsoShapeType.msoLinkedPicture: return "picture";
                    case Microsoft.Office.Core.MsoShapeType.msoLine: return "line";
                    case Microsoft.Office.Core.MsoShapeType.msoFreeform: return "freeform";
                    case Microsoft.Office.Core.MsoShapeType.msoAutoShape: return "shape";
                    case Microsoft.Office.Core.MsoShapeType.msoPlaceholder: return "placeholder";
                    case Microsoft.Office.Core.MsoShapeType.msoChart: return "chart";
                    case Microsoft.Office.Core.MsoShapeType.msoTable: return "table";
                    case Microsoft.Office.Core.MsoShapeType.msoSmartArt: return "SmartArt";
                    case Microsoft.Office.Core.MsoShapeType.msoDiagram: return "SmartArt";
                    case Microsoft.Office.Core.MsoShapeType.msoMedia: return "media";
                    default: return shape.Type.ToString();
                }
            }
            catch { return "shape"; }
        }

        // The notes body is a placeholder on the slide's NotesPage (a separate
        // page object from the slide itself), found by placeholder TYPE rather
        // than a hardcoded index - the notes master can be customized, so
        // "index 2" isn't guaranteed to be the body across every deck.
        private static PowerPoint.Shape ResolveNotesBodyPlaceholder(PowerPoint.Slide slide)
        {
            foreach (PowerPoint.Shape shape in slide.NotesPage.Shapes.Placeholders)
            {
                if (shape.PlaceholderFormat.Type == PowerPoint.PpPlaceholderType.ppPlaceholderBody) return shape;
            }
            return null;
        }

        private static string GetSlideNotesText(PowerPoint.Slide slide)
        {
            PowerPoint.Shape body = ResolveNotesBodyPlaceholder(slide);
            if (body == null) return "";
            if (body.HasTextFrame != Microsoft.Office.Core.MsoTriState.msoTrue) return "";
            if (body.TextFrame.HasText != Microsoft.Office.Core.MsoTriState.msoTrue) return "";
            return body.TextFrame.TextRange.Text;
        }

        // A COM text write never auto-flips direction/alignment for RTL text (typing
        // in the editor does) - decided per write from each paragraph's first strong
        // letter (Bidi.DetectDirection), so a mixed Hebrew/English text box gets each paragraph's own direction. See PowerPointTools.Elements.cs.md.
        private static void ApplyAutoDirection(PowerPoint.TextRange range)
        {
            int count = range.Paragraphs().Count;
            // A paragraph with no letters follows the one before it (Bidi.Resolve); the first keeps what the shape gave it.
            TextDirection previous = TextDirection.Neutral;
            for (int i = 1; i <= count; i++)
            {
                PowerPoint.TextRange paragraph = range.Paragraphs(i, 1);
                previous = Bidi.Resolve(paragraph.Text, previous);
                ApplyParagraphDirection(paragraph, previous);
            }
        }

        // Spaces and punctuation of a right-to-left paragraph get its language (Hebrew, Arabic, ...), as typing with that keyboard gives
        // them; left Latin, "iPhone הוא" loses its space and brackets and the final period jump (checked in real
        // PowerPoint, where this is the lever: a complex-script font alone did nothing). See PowerPointTools.Elements.cs.md.
        private static void MarkRtlNeutrals(PowerPoint.TextRange paragraph)
        {
            string text = paragraph.Text;
            int language = Bidi.RtlLanguageId(text); // Hebrew, Arabic, ... by the paragraph's own letters
            if (language == 0) return;
            foreach (TextSpan span in Bidi.RtlSpans(text))
                paragraph.Characters(span.Start + 1, span.Length).LanguageID = (Microsoft.Office.Core.MsoLanguageID)language;
            // The Latin runs are English: a Hebrew-default Office leaves the Hebrew language on all new text, which draws "F-16" as "-16F".
            foreach (TextSpan span in Bidi.LatinSpans(text))
                paragraph.Characters(span.Start + 1, span.Length).LanguageID = Microsoft.Office.Core.MsoLanguageID.msoLanguageIDEnglishUS;
        }

        // A left-to-right paragraph that holds some Hebrew (a name or label with a Hebrew word in it): all of it English, the Hebrew
        // runs Hebrew. A Hebrew-default Office leaves the Hebrew language on every character, and then "iPhone 15-Pro הוא (v2.1-beta)" and
        // "Forward (הבא)" lose or flip their brackets (checked in real PowerPoint).
        private static void MarkLtrHebrew(PowerPoint.TextRange paragraph)
        {
            string text = paragraph.Text;
            int language = Bidi.RtlLanguageId(text);
            if (language == 0) return;
            paragraph.LanguageID = Microsoft.Office.Core.MsoLanguageID.msoLanguageIDEnglishUS;
            foreach (TextSpan span in Bidi.RtlLetterRuns(text))
                paragraph.Characters(span.Start + 1, span.Length).LanguageID = (Microsoft.Office.Core.MsoLanguageID)language;
        }

        private static void ApplyParagraphDirection(PowerPoint.TextRange range, TextDirection direction)
        {
            switch (direction)
            {
                case TextDirection.Rtl:
                    range.ParagraphFormat.TextDirection = PowerPoint.PpDirection.ppDirectionRightToLeft;
                    // Only the default left alignment is the leftover to flip; centered or justified is deliberate.
                    if (range.ParagraphFormat.Alignment == PowerPoint.PpParagraphAlignment.ppAlignLeft)
                        range.ParagraphFormat.Alignment = PowerPoint.PpParagraphAlignment.ppAlignRight;
                    MarkRtlNeutrals(range);
                    break;
                case TextDirection.Ltr:
                    // Undo an earlier Hebrew write, but never touch the direction of text that is already left-to-right, and keep a
                    // centered or justified alignment: only a right alignment is the leftover to reset.
                    MarkLtrHebrew(range);
                    if (range.ParagraphFormat.TextDirection != PowerPoint.PpDirection.ppDirectionRightToLeft) break;
                    range.ParagraphFormat.TextDirection = PowerPoint.PpDirection.ppDirectionLeftToRight;
                    if (range.ParagraphFormat.Alignment == PowerPoint.PpParagraphAlignment.ppAlignRight)
                        range.ParagraphFormat.Alignment = PowerPoint.PpParagraphAlignment.ppAlignLeft;
                    break;
            }
        }

        // Gives the model an explicit bullet switch instead of typing a literal bullet character (which
        // double-bullets against a placeholder's own native bullet). `bulletStyle` (none/bullet/numbered) wins
        // over `bulleted`; numberStyle/startAt apply to numbered only. Nothing given leaves the existing setting
        // untouched. Callers run it AFTER SetText so it covers every paragraph, whatever its level.
        // See PowerPointTools.Elements.cs.md for the full bug report.
        // Reads and validates the arguments. Callers run it BEFORE any change, so a bad argument leaves nothing half done.
        private static BulletSpec ReadBulletSpec(JsonElement input)
        {
            bool? bulleted = null;
            if (input.TryGetProperty("bulleted", out var el) && (el.ValueKind == JsonValueKind.True || el.ValueKind == JsonValueKind.False))
                bulleted = el.ValueKind == JsonValueKind.True;
            string bulletStyle = input.TryGetProperty("bulletStyle", out var bs) && bs.ValueKind == JsonValueKind.String ? bs.GetString() : null;
            string numberStyle = input.TryGetProperty("numberStyle", out var ns) && ns.ValueKind == JsonValueKind.String ? ns.GetString() : null;
            int? startAt = null;
            if (input.TryGetProperty("startAt", out var sa) && sa.ValueKind != JsonValueKind.Null)
            {
                if (sa.ValueKind != JsonValueKind.Number || !sa.TryGetInt32(out int n))
                    throw new ArgumentException("startAt must be an integer >= 1.");
                startAt = n;
            }

            return BulletSpec.Parse(bulletStyle, bulleted, numberStyle, startAt);
        }

        private static void ApplyBulletSpec(PowerPoint.TextRange range, BulletSpec spec)
        {
            if (spec.Kind == BulletKind.Unchanged) return;
            var bullet = range.ParagraphFormat.Bullet;
            bullet.Visible = spec.Kind == BulletKind.None
                ? Microsoft.Office.Core.MsoTriState.msoFalse
                : Microsoft.Office.Core.MsoTriState.msoTrue;
            if (spec.Kind == BulletKind.Bullet) bullet.Type = PowerPoint.PpBulletType.ppBulletUnnumbered;
            if (spec.Kind != BulletKind.Numbered) return;
            bullet.Type = PowerPoint.PpBulletType.ppBulletNumbered;
            bullet.Style = ToPpNumberedStyle(spec.Style);
            bullet.StartValue = spec.StartAt;
        }

        private static readonly string[] BulletKeys = { "bulleted", "bulletStyle", "numberStyle", "startAt" };

        private static PowerPoint.PpNumberedBulletStyle ToPpNumberedStyle(NumberStyle style)
        {
            switch (style)
            {
                case NumberStyle.AlphaLower: return PowerPoint.PpNumberedBulletStyle.ppBulletAlphaLCPeriod;
                case NumberStyle.AlphaUpper: return PowerPoint.PpNumberedBulletStyle.ppBulletAlphaUCPeriod;
                case NumberStyle.RomanLower: return PowerPoint.PpNumberedBulletStyle.ppBulletRomanLCPeriod;
                case NumberStyle.RomanUpper: return PowerPoint.PpNumberedBulletStyle.ppBulletRomanUCPeriod;
                default: return PowerPoint.PpNumberedBulletStyle.ppBulletArabicPeriod;
            }
        }

        private static ToolResult SetElementText(JsonElement input)
        {
            string text = input.GetProperty("text").GetString();
            PowerPoint.TextRange range = ResolveShape(input).TextFrame.TextRange;
            BulletSpec bullets = ReadBulletSpec(input);
            SetText(range, text, withLevels: true);
            ApplyBulletSpec(range, bullets);
            return new ToolResult { Output = "Text updated." + ReportTextParagraphs(range, 0), Mutated = true };
        }

        private static string ApplySlideNotes(PowerPoint.Slide slide, int slideIndex, JsonElement input)
        {
            PowerPoint.Shape body = ResolveNotesBodyPlaceholder(slide);
            if (body == null)
                throw new InvalidOperationException("Slide " + slideIndex + " has no notes body placeholder.");
            SetText(body.TextFrame.TextRange, input.GetProperty("notes").GetString());
            return "Slide " + slideIndex + " notes updated.";
        }

        // PP-20: left|center|right|justify -> PpParagraphAlignment, mirroring
        // this file's ChartTypes.ByName/SmartArtLayouts.ByName dictionary pattern.
        private static readonly Dictionary<string, PowerPoint.PpParagraphAlignment> AlignmentMap =
            new Dictionary<string, PowerPoint.PpParagraphAlignment>
        {
            ["left"] = PowerPoint.PpParagraphAlignment.ppAlignLeft,
            ["center"] = PowerPoint.PpParagraphAlignment.ppAlignCenter,
            ["right"] = PowerPoint.PpParagraphAlignment.ppAlignRight,
            ["justify"] = PowerPoint.PpParagraphAlignment.ppAlignJustify,
        };

        private static ToolResult SetElementStyle(JsonElement input)
        {
            PowerPoint.Shape shape = ResolveShape(input);
            if (shape.HasTextFrame != Microsoft.Office.Core.MsoTriState.msoTrue)
                throw new ArgumentException("format_element: this shape has no text to style (a table, picture, chart or group). " +
                                            "Use the fill, stroke or opacity fields, or edit_table for a table.");
            PowerPoint.TextRange range = shape.TextFrame.TextRange;
            // paragraphIndex (0-based, with an optional endParagraphIndex) scopes every field of the call to those paragraphs;
            // without it the whole text is styled, as before.
            int firstParagraph = 0;
            if (input.TryGetProperty("paragraphIndex", out var paraEl) && paraEl.ValueKind == JsonValueKind.Number)
            {
                int total = range.Paragraphs().Count;
                firstParagraph = paraEl.GetInt32();
                int lastParagraph = input.TryGetProperty("endParagraphIndex", out var endEl) && endEl.ValueKind == JsonValueKind.Number ? endEl.GetInt32() : firstParagraph;
                if (firstParagraph < 0 || lastParagraph < firstParagraph || lastParagraph >= total)
                    throw new ArgumentException("format_element: paragraphIndex/endParagraphIndex must be within 0-" + (total - 1) + " (this shape has " + total + " paragraph(s)).");
                range = range.Paragraphs(firstParagraph + 1, lastParagraph - firstParagraph + 1);
            }
            var applied = new List<string>();
            string field = null; // the parameter being applied, so a COM failure can name it
            void Apply(string name, Action set) { field = name; set(); applied.Add(name); }

            try
            {
                if (input.TryGetProperty("bold", out var bold))
                    Apply("bold", () => range.Font.Bold = Tri(bold.GetBoolean()));
                if (input.TryGetProperty("italic", out var italic))
                    Apply("italic", () => range.Font.Italic = Tri(italic.GetBoolean()));
                if (input.TryGetProperty("fontSize", out var fontSize))
                    Apply("fontSize", () => range.Font.Size = (float)fontSize.GetDouble());
                if (input.TryGetProperty("color", out var color) && color.ValueKind == JsonValueKind.String)
                    Apply("color", () => range.Font.Color.RGB = ColorUtil.HexToOle(color.GetString()));
                if (input.TryGetProperty("fontName", out var fontName) && fontName.ValueKind == JsonValueKind.String)
                    // Font.Name is only the Latin font; Hebrew and Arabic text is drawn with the complex-script font, so set that
                    // one too, but only when there is such text: a Latin display font has no Hebrew letters.
                    Apply("fontName", () =>
                    {
                        range.Font.Name = fontName.GetString();
                        range.Font.NameComplexScript = fontName.GetString(); // both sets, as Word's font writes do
                    });
                if (input.TryGetProperty("underline", out var underline))
                    Apply("underline", () => range.Font.Underline = Tri(underline.ValueKind == JsonValueKind.True));
                if (input.TryGetProperty("shadow", out var shadow))
                    Apply("shadow", () => range.Font.Shadow = Tri(shadow.ValueKind == JsonValueKind.True));
                if (input.TryGetProperty("alignment", out var align) && align.ValueKind == JsonValueKind.String)
                {
                    if (!AlignmentMap.TryGetValue(align.GetString(), out PowerPoint.PpParagraphAlignment a))
                        throw new ArgumentException("format_element: unknown alignment '" + align.GetString() +
                                                    "'. Valid: " + string.Join(", ", AlignmentMap.Keys) + ".");
                    Apply("alignment", () => range.ParagraphFormat.Alignment = a);
                }
                bool hasLevel = input.TryGetProperty("level", out var levelEl) && levelEl.ValueKind == JsonValueKind.Number;
                bool hasDelta = input.TryGetProperty("delta", out var deltaEl) && deltaEl.ValueKind == JsonValueKind.Number;
                if (hasLevel && hasDelta) throw new ArgumentException("format_element: pass level or delta, not both.");
                if (hasLevel || hasDelta)
                {
                    // Per paragraph: the nesting level of a bullet list (1-5), absolute or relative to what each paragraph has now.
                    Apply(hasLevel ? "level" : "delta", () =>
                    {
                        int count = range.Paragraphs().Count;
                        for (int i = 1; i <= count; i++)
                        {
                            PowerPoint.TextRange p = range.Paragraphs(i, 1);
                            if (p.Text.Trim().Length == 0) continue; // an empty paragraph shows no bullet, so its level is not worth changing
                            int wanted = hasLevel ? levelEl.GetInt32() : p.IndentLevel + deltaEl.GetInt32();
                            p.IndentLevel = Math.Max(1, Math.Min(5, wanted));
                        }
                    });
                }
                if (BulletKeys.Any(k => input.TryGetProperty(k, out var v) && v.ValueKind != JsonValueKind.Null))
                {
                    BulletSpec bullets = ReadBulletSpec(input);
                    Apply("bullets", () => ApplyBulletSpec(range, bullets));
                }
                if (input.TryGetProperty("baselineOffset", out var baseline) && baseline.ValueKind == JsonValueKind.String)
                {
                    string b = baseline.GetString();
                    if (b != "SUPERSCRIPT" && b != "SUBSCRIPT" && b != "NONE")
                        throw new ArgumentException("format_element: unknown baselineOffset '" + b +
                                                    "'. Valid: SUPERSCRIPT, SUBSCRIPT, NONE.");
                    Apply("baselineOffset", () =>
                    {
                        range.Font.Superscript = Tri(b == "SUPERSCRIPT");
                        range.Font.Subscript = Tri(b == "SUBSCRIPT");
                    });
                }
            }
            catch (Exception ex) when (field != null && !(ex is ArgumentException))
            {
                throw new InvalidOperationException("format_element: could not set " + field + " - " + ex.Message);
            }
            // Strikethrough deliberately NOT implemented: this PIA's TextFrame has no
            // Strikethrough member, and Microsoft.Office.Interop.PowerPoint has no
            // TextFrame2 type at all (confirmed absent). See .md for the full story.

            return new ToolResult
            {
                Output = applied.Count > 0
                    ? "Style updated: " + string.Join(", ", applied) + "." + ReportTextParagraphs(range, firstParagraph)
                    : "No recognized style properties were provided - nothing changed.",
                Mutated = applied.Count > 0,
            };
        }

        // Position/size/rotation, or (order) the z-order - one per call.
        private static ToolResult SetElementTransform(JsonElement input)
        {
            string group = RequireOneGroup("set_element_transform", input,
                Group("position/size/rotation", "left", "top", "width", "height", "rotation"),
                Group("order", "order"));
            if (group == "order") return SetElementOrder(input);
            PowerPoint.Shape shape = ResolveTopLevelShape(input, "set_element_transform");
            ApplyTransform(shape, input);
            return new ToolResult { Output = "Transform updated.", Mutated = true };
        }

        // Stacking/z-order control (set_element_transform's order), distinct from its
        // position/size. Only 4 of MsoZOrderCmd's 6 values are exposed - the other
        // two are relative-to-body-text, not meaningful for a slide's z-order stack.
        private static readonly Dictionary<string, Microsoft.Office.Core.MsoZOrderCmd> ZOrderMap = new Dictionary<string, Microsoft.Office.Core.MsoZOrderCmd>
        {
            ["bringToFront"] = Microsoft.Office.Core.MsoZOrderCmd.msoBringToFront,
            ["sendToBack"] = Microsoft.Office.Core.MsoZOrderCmd.msoSendToBack,
            ["bringForward"] = Microsoft.Office.Core.MsoZOrderCmd.msoBringForward,
            ["sendBackward"] = Microsoft.Office.Core.MsoZOrderCmd.msoSendBackward,
        };

        private static ToolResult SetElementOrder(JsonElement input)
        {
            PowerPoint.Shape shape = ResolveTopLevelShape(input, "set_element_transform");
            string order = input.GetProperty("order").GetString();
            Microsoft.Office.Core.MsoZOrderCmd cmd;
            if (!ZOrderMap.TryGetValue(order, out cmd))
                throw new ArgumentException("set_element_transform: unknown order '" + order + "'. Valid: " + string.Join(", ", ZOrderMap.Keys) + ".");
            shape.ZOrder(cmd);
            // ZOrderPosition is 1-based in COM; reported 0-based to match
            // read_slide's shapeIndex convention.
            int newShapeIndex = shape.ZOrderPosition - 1;
            return new ToolResult { Output = "Shape order changed (" + order + ") - now at shapeIndex " + newShapeIndex + ". Other shapes on this slide may have shifted index - re-read the slide (read_slide) before addressing another shape by index in the same run.", Mutated = true };
        }

        private static readonly Dictionary<string, PowerPoint.PpActionType> LinkActions = new Dictionary<string, PowerPoint.PpActionType>
        {
            ["next"] = PowerPoint.PpActionType.ppActionNextSlide,
            ["previous"] = PowerPoint.PpActionType.ppActionPreviousSlide,
            ["first"] = PowerPoint.PpActionType.ppActionFirstSlide,
            ["last"] = PowerPoint.PpActionType.ppActionLastSlide,
        };

        // A click-to-jump button for slideshows. The target slide is stored by its SlideID, so the link survives reordering.
        // Everything is validated before the shape is touched, so a bad index changes nothing.
        private static ToolResult SetElementLink(JsonElement input)
        {
            PowerPoint.Shape shape = ResolveTopLevelShape(input, "set_element_link");
            string target = input.GetProperty("target").GetString() ?? "";
            PowerPoint.Slide slide = null;
            if (target == "slide")
            {
                if (!input.TryGetProperty("targetSlideIndex", out _)) throw new ArgumentException("set_element_link: target \"slide\" needs targetSlideIndex.");
                slide = ResolveSlide(input, "targetSlideIndex");
            }
            else if (target != "none" && !LinkActions.ContainsKey(target))
                throw new ArgumentException("set_element_link: target must be slide, next, previous, first, last or none.");

            // A group refuses click actions outright (checked in real PowerPoint: "Cannot apply action settings to this shape").
            if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoGroup)
                throw new ArgumentException("set_element_link: a group cannot take a link. Call group_element with action:\"ungroup\" first, then link the shape you want.");
            PowerPoint.ActionSetting click = shape.ActionSettings[PowerPoint.PpMouseActivation.ppMouseClick];
            if (click.Action == PowerPoint.PpActionType.ppActionHyperlink) click.Hyperlink.Delete();
            if (target == "none")
            {
                click.Action = PowerPoint.PpActionType.ppActionNone;
                return new ToolResult { Output = "Link removed.", Mutated = true };
            }
            if (slide != null)
            {
                click.Action = PowerPoint.PpActionType.ppActionHyperlink;
                click.Hyperlink.SubAddress = slide.SlideID + "," + slide.SlideIndex + ",Slide " + slide.SlideIndex;
                return new ToolResult { Output = "Clicking the shape now jumps to slide " + (slide.SlideIndex - 1) + " (slideshow only).", Mutated = true };
            }
            click.Action = LinkActions[target];
            return new ToolResult { Output = "Clicking the shape now jumps to the " + target + " slide (slideshow only).", Mutated = true };
        }

        private static ToolResult AddTextBox(JsonElement input)
        {
            if (!input.TryGetProperty("text", out _))
                throw new ArgumentException("add_shape: a text box (no shapeType) needs text.");
            BulletSpec bullets = ReadBulletSpec(input);
            PowerPoint.Slide slide = ResolveSlide(input);
            ReadRect(input, out float left, out float top, out float width, out float height);
            PowerPoint.Shape shape = slide.Shapes.AddTextbox(Microsoft.Office.Core.MsoTextOrientation.msoTextOrientationHorizontal, left, top, width, height);
            string text = input.GetProperty("text").GetString();
            PowerPoint.TextRange range = shape.TextFrame.TextRange;
            SetText(range, text, withLevels: true);
            ApplyBulletSpec(range, bullets);
            string named = ApplyOptionalName(shape, input);
            return new ToolResult { Output = "Text box added" + (named != null ? " (\"" + named + "\")" : "") + "." + ReportTextParagraphs(range, 0), Mutated = true };
        }

        // Shape-name lookup now lives in OfficeAi.Shared.ShapeTypes (Phase 0) -
        // union of this map and Excel's near-identical copy, including this
        // app's rectangle/oval aliases for rect/ellipse.
        // No shapeType means a text box (AddTextBox).
        private static ToolResult AddShape(JsonElement input)
        {
            if (!input.TryGetProperty("shapeType", out _)) return AddTextBox(input);
            PowerPoint.Slide slide = ResolveSlide(input);
            string shapeType = input.GetProperty("shapeType").GetString();
            int autoShapeTypeInt;
            if (!ShapeTypes.ByName.TryGetValue(shapeType, out autoShapeTypeInt))
                throw new ArgumentException("add_shape: unknown shapeType '" + shapeType + "'. Valid: " +
                                            string.Join(", ", ShapeTypes.ByName.Keys) + ".");
            Microsoft.Office.Core.MsoAutoShapeType autoShapeType = (Microsoft.Office.Core.MsoAutoShapeType)autoShapeTypeInt;
            ReadRect(input, out float left, out float top, out float width, out float height);
            PowerPoint.Shape shape = slide.Shapes.AddShape(autoShapeType, left, top, width, height);
            bool hasText = input.TryGetProperty("text", out var text);
            if (hasText) SetText(shape.TextFrame.TextRange, text.GetString());
            string named = ApplyOptionalName(shape, input);
            return new ToolResult { Output = "Shape added" + (named != null ? " (\"" + named + "\")" : "") + "." + (hasText ? ReportTextParagraphs(shape.TextFrame.TextRange, 0) : ""), Mutated = true };
        }

        private static ToolResult DeleteElement(JsonElement input)
        {
            ResolveTopLevelShape(input, "delete_element").Delete();
            return new ToolResult { Output = "Shape deleted.", Mutated = true };
        }

        // Shape.Duplicate() is a native in-place COM clone, uniform across every
        // shape kind (unlike the cross-slide copy_element path's dispatch). The new position
        // is always computed from the ORIGINAL shape's Left/Top, since Duplicate()'s
        // own placement of the copy is unverified. See PowerPointTools.Elements.cs.md.
        private static ToolResult DuplicateElement(JsonElement input)
        {
            PowerPoint.Shape shape = ResolveTopLevelShape(input, "copy_element");
            PowerPoint.ShapeRange range = shape.Duplicate();
            PowerPoint.Shape dup = range[1];

            // Each axis is independent: an explicit left/top is an exact coordinate;
            // an omitted one falls back to the default offset on that axis, not to
            // the original's exact coordinate. See .md for the bug this fixed.
            float offsetX = input.TryGetProperty("offsetX", out var ox) ? (float)ox.GetDouble() : 12f;
            float offsetY = input.TryGetProperty("offsetY", out var oy) ? (float)oy.GetDouble() : 12f;
            dup.Left = input.TryGetProperty("left", out var l) ? (float)l.GetDouble() : shape.Left + offsetX;
            dup.Top = input.TryGetProperty("top", out var t) ? (float)t.GetDouble() : shape.Top + offsetY;

            string named = ApplyOptionalName(dup, input);
            if (named == null)
            {
                // Shape.Duplicate() keeps the EXACT source Name (unlike a UI
                // Ctrl+D/paste, which auto-renames) - dedupe it the same way an
                // explicit name would be. See .md.
                string unique = MakeUniqueNameOnSlide(dup, dup.Name);
                if (unique != dup.Name)
                {
                    dup.Name = unique;
                    named = unique;
                }
            }
            // ZOrderPosition, not slide.Shapes.Count - Duplicate()'s exact
            // insertion point (end of collection vs. adjacent to the source)
            // is unverified; ZOrderPosition is correct either way, same
            // reasoning SetElementOrder/GroupElement already rely on.
            int newShapeIndex = dup.ZOrderPosition - 1;
            return new ToolResult
            {
                Output = "Shape duplicated" + (named != null ? " (\"" + named + "\")" : "") + " - new shape at shapeIndex " + newShapeIndex +
                         ". Other shapes' indices on this slide may have shifted - re-read the slide (read_slide) before addressing another shape by index in the same run.",
                Mutated = true,
            };
        }
    }
}


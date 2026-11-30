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
        // Resolves a layout key to a gallery layout object by display name, not by
        // index - see PowerPointTools.SmartArt.cs.md for why index-based lookup was
        // considered and rejected.
        private static dynamic ResolveSmartArtLayout(string layoutKey)
        {
            string targetName;
            if (!SmartArtLayouts.ByName.TryGetValue(layoutKey, out targetName))
                throw new ArgumentException("edit_smartart: unknown layout '" + layoutKey + "'. Valid: " +
                                            string.Join(", ", SmartArtLayouts.ByName.Keys) + ".");
            dynamic layouts = Globals.ThisAddIn.Application.SmartArtLayouts;
            foreach (dynamic layout in layouts)
            {
                if (string.Equals((string)layout.Name, targetName, StringComparison.OrdinalIgnoreCase))
                {
                    return layout;
                }
            }
            // Distinct from the unknown-key case above: a valid key with no matching
            // gallery entry points at a non-English Office install. See .md.
            throw new InvalidOperationException("edit_smartart: no SmartArt layout named '" + targetName +
                                                "' was found in this Office install's gallery - this install may be " +
                                                "non-English, where the built-in gallery's display names differ from " +
                                                "the standard English ones this tool assumes (see plan Task 6 Step 1).");
        }

        // Lists the SmartArt-bearing shapes on a slide. Ported from WordTools.cs
        // (2026-08-27); addressed as (slideIndex, smartArtIndex-within-slide) rather
        // than a document-wide index since PowerPoint shapes live per-slide. See .md.
        internal static List<dynamic> ListSmartArtShapesOnSlide(PowerPoint.Slide slide)
        {
            var shapes = new List<dynamic>();
            foreach (dynamic shp in slide.Shapes)
            {
                // HasSmartArt is an MsoTriState (-1 == msoTrue), not a bool -
                // the same trap PP-23 hit on the Word side. The try/catch
                // covers shape types that do not expose the property at all.
                try { if ((int)shp.HasSmartArt == -1) shapes.Add(shp); } catch { }
            }
            return shapes;
        }

        // Resolves (slideIndex, smartArtIndex) to a diagram's SmartArt object,
        // with errors that say how many are actually present.
        private static dynamic ResolveSmartArtOnSlide(JsonElement input, string toolName)
        {
            int slideIndex = input.GetProperty("slideIndex").GetInt32();
            PowerPoint.Slides slides = ActivePresentation.Slides;
            if (slideIndex < 0 || slideIndex >= slides.Count)
                throw new ArgumentOutOfRangeException("slideIndex",
                    "slideIndex must be between 0 and " + (slides.Count - 1) + ".");

            var shapes = ListSmartArtShapesOnSlide(slides[slideIndex + 1]);
            if (shapes.Count == 0)
                throw new InvalidOperationException(toolName + ": no SmartArt diagrams on slide " + slideIndex + ".");

            int index = input.TryGetProperty("smartArtIndex", out var si) && si.ValueKind == JsonValueKind.Number
                ? si.GetInt32() : 0;
            if (index < 0 || index >= shapes.Count)
                throw new ArgumentOutOfRangeException("smartArtIndex",
                    "smartArtIndex must be between 0 and " + (shapes.Count - 1) +
                    " (" + shapes.Count + " diagram(s) on slide " + slideIndex + ").");
            return shapes[index].SmartArt;
        }

        private static dynamic ResolveSmartArtGalleryItem(dynamic collection, string query, string toolName, string whatKind)
        {
            dynamic firstMatch = null;
            var namesSeen = new List<string>();
            foreach (dynamic item in collection)
            {
                string name = (string)item.Name;
                namesSeen.Add(name);
                if (firstMatch == null && name.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) firstMatch = item;
            }
            if (firstMatch != null) return firstMatch;
            string available = namesSeen.Count > 20
                ? string.Join(", ", namesSeen.GetRange(0, 20)) + ", ... (" + namesSeen.Count + " total)"
                : string.Join(", ", namesSeen);
            throw new ArgumentException(toolName + ": no " + whatKind + " matching '" + query +
                                        "' found in this Office install's gallery. Available: " + available + ".");
        }

        private static ToolResult ReadSmartArt(JsonElement input)
        {
            int slideIndex = input.GetProperty("slideIndex").GetInt32();
            PowerPoint.Slides slides = ActivePresentation.Slides;
            if (slideIndex < 0 || slideIndex >= slides.Count)
                throw new ArgumentOutOfRangeException("slideIndex",
                    "slideIndex must be between 0 and " + (slides.Count - 1) + ".");

            var shapes = ListSmartArtShapesOnSlide(slides[slideIndex + 1]);
            if (shapes.Count == 0)
                return new ToolResult { Output = "No SmartArt diagrams on slide " + slideIndex + "." };

            // No smartArtIndex given: read every diagram on the slide in one
            // call rather than forcing a round trip per diagram (matches
            // Word's read_smartart.
            bool hasIndex = input.TryGetProperty("smartArtIndex", out var si) && si.ValueKind == JsonValueKind.Number;
            if (!hasIndex)
            {
                var all = new List<string>();
                for (int i = 0; i < shapes.Count; i++) all.Add(ReadOneSmartArt(shapes[i], i, shapes.Count));
                return new ToolResult { Output = string.Join("\n\n", all) };
            }

            int index = si.GetInt32();
            if (index < 0 || index >= shapes.Count)
                throw new ArgumentOutOfRangeException("smartArtIndex",
                    "smartArtIndex must be between 0 and " + (shapes.Count - 1) +
                    " (" + shapes.Count + " diagram(s) on slide " + slideIndex + ").");
            return new ToolResult { Output = ReadOneSmartArt(shapes[index], index, shapes.Count) };
        }

        private static string ReadOneSmartArt(dynamic shape, int index, int total)
        {
            dynamic smartArt = shape.SmartArt;
            dynamic nodes = smartArt.Nodes;
            int count = (int)nodes.Count;
            var sb = new StringBuilder();
            sb.AppendLine("SmartArt " + index + " of " + total + " (" + count + " node(s)):");
            for (int i = 1; i <= count; i++)
            {
                dynamic node = nodes.Item(i);
                string text = "";
                try { text = (string)node.TextFrame2.TextRange.Text; } catch { }
                sb.AppendLine("[" + (i - 1) + "] " + text);
            }
            return sb.ToString().TrimEnd();
        }

        // Node text is TextFrame2, which ApplyAutoDirection (TextRange) cannot take. Sets only the paragraph
        // direction, not alignment: the layout owns alignment (PowerPoint's own UI writes just rtl="1").
        // Left-to-right text only resets a node that is currently right-to-left.
        private static void SetNodeText(dynamic node, string text)
        {
            text = TextUtil.NormalizeParagraphBreaks(text);
            node.TextFrame2.TextRange.Text = text;
            dynamic paragraph = node.TextFrame2.TextRange.ParagraphFormat;
            switch (TextUtil.DetectDirection(text))
            {
                case TextDirection.Rtl:
                    paragraph.TextDirection = (int)Microsoft.Office.Core.MsoTextDirection.msoTextDirectionRightToLeft;
                    break;
                case TextDirection.Ltr:
                    if ((int)paragraph.TextDirection == (int)Microsoft.Office.Core.MsoTextDirection.msoTextDirectionRightToLeft)
                        paragraph.TextDirection = (int)Microsoft.Office.Core.MsoTextDirection.msoTextDirectionLeftToRight;
                    break;
            }
        }

        private static ToolResult EditSmartArt(JsonElement input)
        {
            string kind = input.GetProperty("kind").GetString();
            if (kind == "create") return AddSmartArt(input);
            dynamic smartArt = ResolveSmartArtOnSlide(input, "edit_smartart");
            dynamic nodes = smartArt.Nodes;
            switch (kind)
            {
                case "set_text":
                {
                    int nodeIndex = input.GetProperty("nodeIndex").GetInt32();
                    int count = (int)nodes.Count;
                    if (nodeIndex < 0 || nodeIndex >= count)
                        throw new ArgumentOutOfRangeException("nodeIndex", "nodeIndex must be between 0 and " + (count - 1) + " (" + count + " node(s)).");
                    SetNodeText(nodes.Item(nodeIndex + 1), input.GetProperty("text").GetString());
                    return new ToolResult { Output = "Node " + nodeIndex + " updated.", Mutated = true };
                }
                case "add_node":
                {
                    dynamic newNode = nodes.Add();
                    if (input.TryGetProperty("text", out var textEl) && textEl.ValueKind == JsonValueKind.String)
                        SetNodeText(newNode, textEl.GetString());
                    return new ToolResult { Output = "Node added at index " + ((int)nodes.Count - 1) + ".", Mutated = true };
                }
                case "delete_node":
                {
                    int nodeIndex = input.GetProperty("nodeIndex").GetInt32();
                    int count = (int)nodes.Count;
                    if (nodeIndex < 0 || nodeIndex >= count)
                        throw new ArgumentOutOfRangeException("nodeIndex", "nodeIndex must be between 0 and " + (count - 1) + " (" + count + " node(s)).");
                    nodes.Item(nodeIndex + 1).Delete();
                    return new ToolResult { Output = "Node " + nodeIndex + " deleted. Later node indices have shifted - re-read (read_slide view=smartart) before another node edit in the same run.", Mutated = true };
                }
                case "set_style":
                {
                    bool changed = false;
                    if (input.TryGetProperty("colorName", out var cnEl) && cnEl.ValueKind == JsonValueKind.String)
                    {
                        dynamic colors = Globals.ThisAddIn.Application.SmartArtColors;
                        smartArt.Color = ResolveSmartArtGalleryItem(colors, cnEl.GetString(), "edit_smartart", "color scheme");
                        changed = true;
                    }
                    if (input.TryGetProperty("quickStyleName", out var qsEl) && qsEl.ValueKind == JsonValueKind.String)
                    {
                        dynamic quickStyles = Globals.ThisAddIn.Application.SmartArtQuickStyles;
                        smartArt.QuickStyle = ResolveSmartArtGalleryItem(quickStyles, qsEl.GetString(), "edit_smartart", "quick style");
                        changed = true;
                    }
                    if (!changed)
                        throw new ArgumentException("edit_smartart: set_style requires at least one of colorName or quickStyleName.");
                    return new ToolResult { Output = "SmartArt style updated.", Mutated = true };
                }
                case "set_layout":
                {
                    string layoutKey = input.GetProperty("layout").GetString();
                    smartArt.Layout = ResolveSmartArtLayout(layoutKey);
                    return new ToolResult { Output = "SmartArt layout changed to '" + layoutKey + "'.", Mutated = true };
                }
                case "set_direction":
                {
                    if (!input.TryGetProperty("reverse", out _))
                        throw new ArgumentException("edit_smartart: set_direction needs reverse (true = right-to-left flow, false = left-to-right).");
                    bool reverse = ToolArgs.OptionalFlag(input, "reverse");
                    smartArt.Reverse = (int)Tri(reverse);
                    if (((int)smartArt.Reverse == (int)Microsoft.Office.Core.MsoTriState.msoTrue) != reverse)
                        throw new InvalidOperationException("edit_smartart: this layout did not accept reverse = " + (reverse ? "true" : "false") + " - its flow cannot be reversed.");
                    return new ToolResult { Output = "SmartArt flow is now " + (reverse ? "right-to-left" : "left-to-right") + ".", Mutated = true };
                }
                default:
                    throw new ArgumentException("edit_smartart: unknown kind '" + kind + "'. Valid: create, set_text, add_node, delete_node, set_style, set_layout, set_direction.");
            }
        }

        private static ToolResult AddSmartArt(JsonElement input)
        {
            int slideIndex = input.GetProperty("slideIndex").GetInt32();
            string layoutKey = input.GetProperty("layout").GetString();
            ReadRectDefaulted(input, 300f, out float left, out float top, out float width, out float height);

            dynamic layout = ResolveSmartArtLayout(layoutKey);
            PowerPoint.Slide slide = ResolveSlide(input);
            dynamic shape = slide.Shapes.AddSmartArt(layout, left, top, width, height);
            dynamic smartArt = shape.SmartArt;

            // AddSmartArt seeds the diagram with the layout's own default "[Text]"
            // placeholder nodes - clear them first or requested items append after
            // them instead of replacing them (PP-23 fix). See .md.
            dynamic existingNodes = smartArt.Nodes;
            for (int i = (int)existingNodes.Count; i >= 1; i--)
            {
                existingNodes.Item(i).Delete();
            }

            // A flat item list maps
            // 1:1 to sequential top-level nodes, no nested tree-building needed.
            foreach (JsonElement item in input.GetProperty("items").EnumerateArray())
            {
                dynamic node = smartArt.Nodes.Add();
                SetNodeText(node, item.GetString());
            }
            string named = ApplyOptionalName((PowerPoint.Shape)shape, input);
            return new ToolResult { Output = "SmartArt added" + (named != null ? " (\"" + named + "\")" : "") + ".", Mutated = true };
        }

    }
}


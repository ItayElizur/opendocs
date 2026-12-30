using System.Collections.Generic;
using System.Diagnostics;
using System.Text.Json;
using System.Threading.Tasks;
using OfficeAi.Shared;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointAiAddIn
{
    public partial class TaskPaneHost : PaneHostBase
    {
        private readonly PowerPoint.Presentation _presentation;
        private readonly int _hwnd;
        private string _chatId;

        // Deliberately does NOT dereference _presentation here - doing so at this
        // exact COM timing silently kills the add-in connection. See
        // TaskPaneHost.cs.md for the confirmed repro (kept in sync with
        // WordAiAddIn/TaskPaneHost.cs.md's identical note).
        public TaskPaneHost(PowerPoint.Presentation presentation, int hwnd) : base("PowerPointAiAddIn")
        {
            _presentation = presentation;
            _hwnd = hwnd;
        }

        // Reading the id of an unsaved file that has been closed throws; Execute then reports the closed document.
        private string ChatIdOrNull()
        {
            try { return GetChatId(); }
            catch (System.Runtime.InteropServices.COMException) { return null; }
        }

        protected override Task<ToolResult> ExecuteTool(string name, JsonElement input)
        {
            // Read-only, document-independent, and slow (network): runs off the UI thread, not through Execute().
            if (name == "search_contacts") return ExchangeContacts.RunToolAsync(input);
            ToolResult result = PowerPointTools.Execute(_presentation, ChatIdOrNull(), name, input);
            // The write may have changed a paragraph's level or the shape's text without moving the selection, so
            // PowerPoint raises no event: send the selection context again, or the next turn starts from the old one.
            if (result.Mutated)
            {
                try
                {
                    ForgetSelectionSignature();
                    OnSelectionChanged(_presentation.Windows[1].Selection); // this pane's own window, not whichever is in front
                }
                catch (System.Exception ex) { DebugLog.WriteException("ExecuteTool: refresh selection", ex); }
            }
            return Task.FromResult(result);
        }

        // save_skill with includeOpenDocument: SaveCopyAs leaves the open presentation as it is.
        // NOT VERIFIED inside the running add-in (SaveCopyAs checked in a separate PowerPoint instance).
        protected override string SaveCopyOfOpenDocument(string folder)
        {
            string path = System.IO.Path.Combine(folder, SkillCopyName(_presentation.Name) + ".pptx");
            _presentation.SaveCopyAs(path, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
            return path;
        }

        // A saved id is cached permanently; an "unsaved-" id is re-checked against
        // the presentation's Path on each call, so the first use after save migrates
        // chat history/doc settings onto the real per-file id. See TaskPaneHost.cs.md
        // (kept in sync with WordAiAddIn/TaskPaneHost.cs.md's identical rationale).
        protected override string GetChatId()
        {
            if (_chatId != null && !_chatId.StartsWith("unsaved-")) return _chatId;

            if (string.IsNullOrEmpty(_presentation.Path))
            {
                // Unsaved presentation: FullName falls back to a temp Name
                // (e.g. "Presentation1"), not stable/unique across panes - pid+hwnd
                // avoids collisions between two different unsaved presentations.
                return _chatId ?? (_chatId = "unsaved-" + Process.GetCurrentProcess().Id + "-" + _hwnd);
            }

            string saved = ChatStore.ChatIdForFile(_presentation.FullName);
            if (_chatId != null)
            {
                ChatStore.Migrate("PowerPointAiAddIn", _chatId, saved);
            }
            // Sticky: a later Save As does NOT re-key. See TaskPaneHost.cs.md.
            return _chatId = saved;
        }

        protected override void SetEditingMode(EditingMode mode)
        {
            PowerPointTools.SetMode(GetChatId(), mode);
        }

        protected override int GetOfficeUiLanguageId()
        {
            return Globals.ThisAddIn.GetOfficeUiLanguageId();
        }

        // FT-2 Task 3: called from ThisAddIn's WindowSelectionChange handler.
        // Debounced through PaneHostBase.PostSelection (Task 1) -
        // WindowSelectionChange fires on every shape click during ordinary
        // editing and would flood the WebView2 bridge otherwise.
        public void OnSelectionChanged(PowerPoint.Selection sel)
        {
            switch (sel.Type)
            {
                case PowerPoint.PpSelectionType.ppSelectionSlides:
                    OnSlidesSelected(sel);
                    break;
                case PowerPoint.PpSelectionType.ppSelectionShapes:
                    OnShapesSelected(sel);
                    break;
                case PowerPoint.PpSelectionType.ppSelectionText:
                    OnTextSelected(sel);
                    break;
                default:
                    PostSelection(new { kind = "selection-changed", app = "powerpoint", hasSelection = false }, "ppt:none");
                    break;
            }
        }

        // Task 3 Step 7: the slide sorter's multi-select reports the whole list.
        private void OnSlidesSelected(PowerPoint.Selection sel)
        {
            var indexes = new List<int>();
            // Task 3 Step 3: Slides is 1-based in COM, ResolveShape's tools
            // are 0-based - convert once, here, and never again downstream.
            foreach (PowerPoint.Slide s in sel.SlideRange) indexes.Add(s.SlideIndex - 1);
            // Surfaces the layout name for direct use (e.g. edit_master_element's
            // layoutName). Reflects the FIRST selected slide only.
            string layoutName = null;
            try { layoutName = sel.SlideRange[1].CustomLayout.Name; } catch { }
            string signature = "ppt:slides:" + string.Join(",", indexes);
            PostSelection(new
            {
                kind = "selection-changed",
                app = "powerpoint",
                selKind = "slides",
                hasSelection = true,
                slideIndexes = indexes,
                layoutName,
            }, signature);
        }

        private void OnShapesSelected(PowerPoint.Selection sel)
        {
            PowerPoint.Slide slide = sel.SlideRange[1];
            int slideIndex = slide.SlideIndex - 1;
            // User-requested (2026-09-22): same layoutName addition as
            // OnSlidesSelected - well-defined here since a shape selection
            // is always within exactly one slide.
            string layoutName = null;
            try { layoutName = slide.CustomLayout.Name; } catch { }
            var shapeIndexes = new List<int>();
            var names = new List<string>();
            var previews = new List<string>();
            int count = 0;
            foreach (PowerPoint.Shape shape in sel.ShapeRange)
            {
                shapeIndexes.Add(ShapeIndexInSlide(slide, shape));
                // Task 3 Step 4: names are far more meaningful to a model than
                // a bare index and cost nothing to include.
                names.Add(shape.Name);
                // Task 3 Step 5: capped preview, at most 5 shapes - HasTextFrame
                // must be checked first, reading TextRange.Text on a shape with
                // no text frame throws.
                if (count < 5)
                {
                    string preview = "";
                    try
                    {
                        if (shape.HasTextFrame == Microsoft.Office.Core.MsoTriState.msoTrue &&
                            shape.TextFrame.HasText == Microsoft.Office.Core.MsoTriState.msoTrue)
                        {
                            preview = shape.TextFrame.TextRange.Text;
                            if (preview.Length > 80) preview = preview.Substring(0, 80);
                        }
                    }
                    catch { /* best-effort preview only */ }
                    previews.Add(preview);
                }
                count++;
            }
            string signature = "ppt:shapes:" + slideIndex + ":" + string.Join(",", shapeIndexes);
            PostSelection(new
            {
                kind = "selection-changed",
                app = "powerpoint",
                selKind = "shapes",
                hasSelection = true,
                slideIndex,
                shapeIndexes,
                names,
                textPreview = previews,
                layoutName,
            }, signature);
        }

        // Task 3 Step 6: a text cursor/selection inside one shape - a
        // sub-selection of the shape, not the shape itself.
        private void OnTextSelected(PowerPoint.Selection sel)
        {
            PowerPoint.Slide slide = sel.SlideRange[1];
            int slideIndex = slide.SlideIndex - 1;
            string layoutName = null;
            try { layoutName = slide.CustomLayout.Name; } catch { }
            PowerPoint.Shape shape = sel.ShapeRange[1];
            int shapeIndex = ShapeIndexInSlide(slide, shape);
            string text = "";
            try { text = sel.TextRange.Text ?? ""; }
            catch { /* best-effort */ }
            if (text.Length > 2000) text = text.Substring(0, 2000);
            // Level, bullet and direction of the selected paragraphs, with their index within the shape (the index
            // format_element's paragraphIndex takes). Skipped for a very long selection: this runs on every selection change.
            string paragraphs = null;
            try
            {
                PowerPoint.TextRange selected = sel.TextRange;
                if (selected.Paragraphs().Count <= 30)
                {
                    PowerPoint.TextRange whole = shape.TextFrame.TextRange;
                    int selStart = selected.Start;
                    int before = selStart <= 1 ? 0 : whole.Characters(1, selStart - 1).Paragraphs().Count;
                    // A selection that starts inside a paragraph is counted in the paragraph before it.
                    if (before > 0 && !whole.Characters(selStart - 1, 1).Text.EndsWith("\r")) before--;
                    paragraphs = PowerPointTools.DescribeTextParagraphs(selected, before, true);
                }
            }
            catch { /* best-effort */ }
            // paragraphs is in the signature: changing a level or a bullet leaves the text as it was, and an unchanged
            // signature is dropped as a repeat, which would leave the model with the old levels.
            string signature = "ppt:text:" + slideIndex + ":" + shapeIndex + ":" + text.GetHashCode() + ":" + (paragraphs ?? "").GetHashCode();
            PostSelection(new
            {
                kind = "selection-changed",
                app = "powerpoint",
                selKind = "shapeText",
                hasSelection = true,
                slideIndex,
                shapeIndex,
                text,
                paragraphs,
                layoutName,
            }, signature);
        }

        // Shapes selected via Sel.ShapeRange don't carry their own 0-based
        // position within the slide's Shapes collection (the form
        // ResolveShape/the tools take) - Id is unique per slide and stable,
        // unlike Name, so this searches for it once per selected shape.
        private static int ShapeIndexInSlide(PowerPoint.Slide slide, PowerPoint.Shape shape)
        {
            for (int i = 1; i <= slide.Shapes.Count; i++)
            {
                if (slide.Shapes[i].Id == shape.Id) return i - 1;
            }
            return -1;
        }
    }
}

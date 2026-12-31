using System.Diagnostics;
using System.Text.Json;
using System.Threading.Tasks;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    public partial class TaskPaneHost : PaneHostBase
    {
        private readonly Word.Document _document;
        private readonly int _hwnd;
        private string _chatId;

        // Set by ThisAddIn when the prototype's frameless pane hosts this control (FramelessPane.cs.md).
        public bool Frameless;
        public System.Action ClosePaneRequested;
        protected override bool FramelessChrome { get { return Frameless; } }
        protected override void OnClosePane() { var close = ClosePaneRequested; if (close != null) close(); }

        // Deliberately does not dereference _document here - doing so at this exact
        // COM timing silently kills the add-in connection. See TaskPaneHost.cs.md.
        public TaskPaneHost(Word.Document document, int hwnd) : base("WordAiAddIn")
        {
            _document = document;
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
            ToolResult result = WordTools.Execute(_document, ChatIdOrNull(), name, input);
            // The write may have changed list levels or text without moving the selection, so Word raises no event: send
            // the selection context again, or the next turn starts from the old one.
            if (result.Mutated)
            {
                try
                {
                    ForgetSelectionSignature();
                    OnSelectionChanged(_document.ActiveWindow.Selection);
                }
                catch (System.Exception ex) { DebugLog.WriteException("ExecuteTool: refresh selection", ex); }
            }
            return Task.FromResult(result);
        }

        // save_skill with includeOpenDocument: an export of the whole body (with styles, headers and footers) as a .docx. Not
        // Document.SaveCopyAs, which never returned in a live test; ExportFragment leaves the open document untouched.
        // NOT VERIFIED inside the running add-in (checked in a separate Word instance).
        protected override string SaveCopyOfOpenDocument(string folder)
        {
            string path = System.IO.Path.Combine(folder, SkillCopyName(_document.Name) + ".docx");
            _document.Content.ExportFragment(path, Word.WdSaveFormat.wdFormatXMLDocument);
            return path;
        }

        // A saved id is cached permanently; an "unsaved-" id is re-checked against
        // the document's Path on each call, so the first use after save migrates
        // chat history/doc settings onto the real per-file id. See TaskPaneHost.cs.md.
        protected override string GetChatId()
        {
            if (_chatId != null && !_chatId.StartsWith("unsaved-")) return _chatId;

            if (string.IsNullOrEmpty(_document.Path))
            {
                // Unsaved document: Document.FullName falls back to a temp Name
                // (e.g. "Document1"), not stable/unique across panes - pid+hwnd
                // avoids collisions between two different unsaved documents.
                return _chatId ?? (_chatId = "unsaved-" + Process.GetCurrentProcess().Id + "-" + _hwnd);
            }

            string saved = ChatStore.ChatIdForFile(_document.FullName);
            if (_chatId != null)
            {
                ChatStore.Migrate("WordAiAddIn", _chatId, saved);
            }
            // Sticky: once set to a saved id, a later Save As does NOT re-key -
            // the conversation stays with the id first saved to, not the copy.
            // See TaskPaneHost.cs.md.
            return _chatId = saved;
        }

        protected override void SetEditingMode(EditingMode mode)
        {
            WordTools.SetMode(GetChatId(), mode);
        }

        protected override int GetOfficeUiLanguageId()
        {
            return Globals.ThisAddIn.GetOfficeUiLanguageId();
        }

        public void OnSelectionChanged(Word.Selection selection)
        {
            // selection.Text is null (not "") for a shape selection even though
            // Start != End - the null-coalesce below avoids an NRE on chart/SmartArt
            // clicks. See TaskPaneHost.cs.md.
            bool hasSelection = selection.Start != selection.End;
            string fullText = hasSelection ? (selection.Text ?? "") : "";
            if (fullText.Length > 24000) fullText = fullText.Substring(0, 24000);
            string preview = fullText.Length > 40 ? fullText.Substring(0, 40) : fullText;

            // 0-based start/end paragraph indices covering the selection, so the
            // model can target replace_blocks on exactly what's selected instead
            // of falling back to insert_content. See TaskPaneHost.cs.md.
            int startBlockIndex = -1, endBlockIndex = -1;
            string listItems = null;
            if (hasSelection)
            {
                // Counted in one call: Paragraphs[i] is not a direct lookup (it re-walks the document from its start), so
                // looping over it cost O(n squared) on every selection change. Same answer as that loop (checked on every
                // start/end pair of a small document). See TaskPaneHost.cs.md.
                Word.Paragraphs selected = selection.Range.Paragraphs;
                int firstStart = selected.First.Range.Start;
                startBlockIndex = firstStart == 0 ? 0 : selection.Document.Range(0, firstStart).Paragraphs.Count;
                endBlockIndex = startBlockIndex + selected.Count - 1;
                listItems = DescribeListItems(selection, startBlockIndex, endBlockIndex);
            }

            // Detects a selected table/chart/SmartArt and reports the same 0-based
            // index used by read_object (kind table/chart/smartart). See TaskPaneHost.cs.md.
            string objectKind = null;
            int objectIndex = -1;
            try
            {
                bool withinTable = (bool)selection.get_Information(Word.WdInformation.wdWithInTable);
                int inlineCount = selection.InlineShapes.Count;
                if (withinTable)
                {
                    Word.Table selTable = selection.Tables[1];
                    Word.Tables allTables = selection.Document.Tables;
                    for (int i = 0; i < allTables.Count; i++)
                    {
                        if (allTables[i + 1].Range.Start == selTable.Range.Start) { objectKind = "table"; objectIndex = i; break; }
                    }
                }
                else if (inlineCount > 0)
                {
                    objectKind = ClassifySelectedShape(selection.Document, selection.InlineShapes[1], out objectIndex);
                }
                else
                {
                    dynamic shapeRange = selection.ShapeRange;
                    int shapeRangeCount = (int)shapeRange.Count;
                    if (shapeRangeCount > 0)
                    {
                        objectKind = ClassifySelectedShape(selection.Document, shapeRange[1], out objectIndex);
                    }
                }
            }
            catch (System.Exception ex)
            {
                // Logged rather than silently swallowed - "no pointer shown" could
                // mean this throws every time, not just finds nothing. See TaskPaneHost.cs.md.
                DebugLog.WriteException("OnSelectionChanged: object detection", ex);
            }

            // Nothing selected and no object, cursor in the body text: only a flag, no paragraph count (that count cost up to a few
            // hundred ms per caret pause in a very large document). The tools resolve the cursor themselves when they run (atCursor).
            bool caretInBody = !hasSelection && objectKind == null && selection.StoryType == Word.WdStoryType.wdMainTextStory;

            // A plain click inside a table cell or on a chart/SmartArt shape does
            // NOT set Start != End the way dragging across text does, so a detected
            // object also counts as "has selection" downstream. See TaskPaneHost.cs.md.
            bool effectiveHasSelection = hasSelection || objectKind != null;

            // Routed through the shared debounce - WindowSelectionChange fires on
            // every caret move, same as Excel/PowerPoint's selection events.
            // listItems is in the signature: demoting a list item changes it without moving the selection, and an unchanged
            // signature is dropped as a repeat, which would leave the model with the old levels.
            string signature = "word:" + selection.Start + "-" + selection.End + ":" + (listItems ?? "").GetHashCode();
            PostSelection(new
            {
                kind = "selection-changed",
                hasSelection = effectiveHasSelection,
                preview,
                fullText,
                startBlockIndex,
                endBlockIndex,
                listItems,
                objectKind,
                objectIndex,
                caretInBody,
            }, signature);
        }

        // "3 bullet L1, 4 bullet L2, 5 number L1" for the list paragraphs in a small selection, so the model
        // can tell a selected list from plain text. Capped: this runs on every selection change.
        private static string DescribeListItems(Word.Selection selection, int start, int end)
        {
            if (end - start >= 30) return null;
            var parts = new System.Collections.Generic.List<string>();
            int i = start;
            // The selection's own paragraphs, walked forward: Paragraphs[i] re-walks the document from its start.
            foreach (Word.Paragraph p in selection.Paragraphs)
            {
                if (i > end) break;
                Word.Range r = p.Range;
                if (r.ListFormat.ListType != Word.WdListType.wdListNoNumbering)
                    parts.Add(i + " " + (WordTools.IsBulletItem(r) ? "bullet" : "number") + " L" + r.ListFormat.ListLevelNumber);
                i++;
            }
            return parts.Count == 0 ? null : string.Join(", ", parts);
        }

        // Matches a selected shape against WordTools.ListChartShapes/ListSmartArtShapes
        // by .Name, reusing those tools' own addressing instead of a second copy of
        // the HasChart/HasSmartArt comparison logic.
        private static string ClassifySelectedShape(dynamic doc, dynamic shape, out int index)
        {
            index = -1;
            string name;
            try { name = (string)shape.Name; }
            catch (System.Exception ex) { DebugLog.WriteException("ClassifySelectedShape: shape.Name", ex); return null; }

            bool hasChart = false, hasSmartArt = false;
            try { hasChart = (int)shape.HasChart == -1; } catch (System.Exception ex) { DebugLog.WriteException("ClassifySelectedShape: shape.HasChart", ex); }
            try { hasSmartArt = (int)shape.HasSmartArt == -1; } catch (System.Exception ex) { DebugLog.WriteException("ClassifySelectedShape: shape.HasSmartArt", ex); }

            if (hasChart)
            {
                var charts = WordTools.ListChartShapes(doc);
                for (int i = 0; i < charts.Count; i++)
                {
                    string n = null; try { n = (string)charts[i].Name; } catch { }
                    if (n == name) { index = i; return "chart"; }
                }
            }
            if (hasSmartArt)
            {
                var arts = WordTools.ListSmartArtShapes(doc);
                for (int i = 0; i < arts.Count; i++)
                {
                    string n = null; try { n = (string)arts[i].Name; } catch { }
                    if (n == name) { index = i; return "smartart"; }
                }
            }
            return null;
        }
    }
}

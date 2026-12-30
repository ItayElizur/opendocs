using System;
using System.Collections.Generic;
using Microsoft.Office.Tools;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    public partial class ThisAddIn
    {
        // Before VSTO creates the add-in, so its own DLLs load even where Office ignores the .dll.config.
        static ThisAddIn() { DependencyResolver.Register(); }

        private sealed class PaneEntry
        {
            public CustomTaskPane Pane;
            public TaskPaneHost Control;
            public object Doc;
            public FramelessPane Frameless; // set instead of Pane when the prototype is on

            public bool Visible
            {
                get { return Frameless != null ? Frameless.Visible : Pane.Visible; }
                set { if (Frameless != null) Frameless.Visible = value; else Pane.Visible = value; }
            }
        }

        // Keyed by the window's Hwnd rather than the Word.Window RCW: reference
        // equality on an RCW is not reliable across separate COM calls, while
        // Hwnd is a stable int, unique per top-level document window.
        private readonly Dictionary<int, PaneEntry> _panes = new Dictionary<int, PaneEntry>();

        // Guards against reentrancy into EnsurePaneFor for the same hwnd - prevents
        // a second TaskPaneHost/WebViewBridgeHost racing to open a WebView2
        // environment on the same user-data folder. See ThisAddIn.cs.md.
        private readonly HashSet<int> _paneCreationInProgress = new HashSet<int>();

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            this.Application.WindowActivate += Application_WindowActivate;
            this.Application.DocumentBeforeClose += Application_DocumentBeforeClose;
            this.Application.WindowSelectionChange += Application_WindowSelectionChange;

            // Guarded (unlike other EnsurePaneFor call sites) because Word can start
            // on its "Start Screen" template chooser, where ActiveWindow may not be
            // a normal, fully-formed Word.Window. See ThisAddIn.cs.md.
            try
            {
                Word.Window active = this.Application.ActiveWindow;
                if (active != null) EnsurePaneFor(active);
            }
            catch { }
        }

        private void RemovePane(PaneEntry entry)
        {
            if (entry.Frameless != null) { entry.Frameless.Dispose(); return; }
            entry.Pane.Visible = false;
            this.CustomTaskPanes.Remove(entry.Pane);
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            foreach (PaneEntry entry in _panes.Values)
                if (entry.Frameless != null) try { entry.Frameless.Dispose(); } catch { }

            this.Application.WindowActivate -= Application_WindowActivate;
            this.Application.DocumentBeforeClose -= Application_DocumentBeforeClose;
            this.Application.WindowSelectionChange -= Application_WindowSelectionChange;
        }

        // Single COM call site for the UI language id; Ribbon.cs/TaskPaneHost.cs
        // delegate here instead of re-issuing the call. Degrades to 0 ("not Hebrew")
        // on failure rather than risk breaking pane creation. See ThisAddIn.cs.md.
        public int GetOfficeUiLanguageId()
        {
            try
            {
                return this.Application.LanguageSettings.LanguageID[Microsoft.Office.Core.MsoAppLanguageID.msoLanguageIDUI];
            }
            catch
            {
                return 0;
            }
        }

        // The task pane's native title bar is a UI surface separate from the
        // ribbon/WebView2 content, so it needs its own call site.
        private string PaneTitle()
        {
            return OfficeLanguage.ResolveBrandName(GetOfficeUiLanguageId());
        }

        // Lazy: only reachable from WindowActivate, TogglePane, and the single
        // startup call above - a document whose window is never activated pays
        // no WebView2 cost.
        private PaneEntry EnsurePaneFor(Word.Window window)
        {
            int hwnd = window.Hwnd;
            PaneEntry existing;
            if (_panes.TryGetValue(hwnd, out existing))
            {
                // File > Open from an untouched blank document can reuse the window (same hwnd) for the
                // opened file; drop a pane whose document is no longer the window's. See ThisAddIn.cs.md.
                if (OfficeAi.Shared.ComIdentity.SameOrUnknown(existing.Doc, () => window.Document)) return existing;
                _panes.Remove(hwnd);
                try { RemovePane(existing); } catch { }
                try { existing.Control.Dispose(); } catch { }
            }

            // Add returns false if hwnd is already present, so a reentrant call for
            // the same window bails out here (see _paneCreationInProgress above).
            if (!_paneCreationInProgress.Add(hwnd)) return null;
            try
            {
                Word.Document doc = window.Document;
                TaskPaneHost control = new TaskPaneHost(doc, hwnd);
                PaneEntry entry = new PaneEntry { Control = control, Doc = doc };
                if (FramelessPane.Enabled) entry.Frameless = FramelessPane.TryCreate(hwnd, control);
                if (entry.Frameless != null)
                {
                    control.Frameless = true;
                    control.ClosePaneRequested = () => { entry.Visible = false; };
                }
                if (entry.Frameless == null)
                {
                    entry.Pane = this.CustomTaskPanes.Add(control, PaneTitle(), window);
                    entry.Pane.Width = 420;
                }
                entry.Visible = true;

                _panes[hwnd] = entry;
                return entry;
            }
            finally
            {
                _paneCreationInProgress.Remove(hwnd);
            }
        }


        // Single hook covering every path that produces a window needing a pane:
        // File > Open, File > New, a double-clicked file, View > New Window.
        private void Application_WindowActivate(Word.Document doc, Word.Window window)
        {
            try { EnsurePaneFor(window); }
            catch { /* pane creation is best-effort; never break the add-in connection */ }
        }

        // Two-pass shape (collect hwnds, then mutate) avoids mutating _panes
        // while enumerating a COM collection that may itself change.
        private void Application_DocumentBeforeClose(Word.Document doc, ref bool cancel)
        {
            try
            {
                var toRemove = new List<int>();
                foreach (Word.Window w in doc.Windows) toRemove.Add(w.Hwnd);
                foreach (int hwnd in toRemove)
                {
                    PaneEntry entry;
                    if (!_panes.TryGetValue(hwnd, out entry)) continue;
                    // One last GetChatId() check before the pane goes away - covers
                    // "save, then immediately close" (no after-save event to hook).
                    entry.Control.FlushChatIdMigration();
                    _panes.Remove(hwnd);
                    RemovePane(entry);
                    entry.Control.Dispose();
                }
            }
            catch { }
        }

        // Routed to the pane owning the selection's window - without this, a
        // selection in window B would push selected text into window A's
        // chat context, a silent cross-document data leak into the prompt.
        private void Application_WindowSelectionChange(Word.Selection selection)
        {
            try
            {
                PaneEntry entry;
                if (_panes.TryGetValue(selection.Document.ActiveWindow.Hwnd, out entry))
                {
                    entry.Control.OnSelectionChanged(selection);
                }
            }
            catch (Exception ex)
            {
                // Best-effort - must never crash the COM event sink. Logged (not
                // silently dropped) since a throw here could fully explain
                // "only one OnSelectionChanged logged despite several clicks". See ThisAddIn.cs.md.
                OfficeAi.Shared.DebugLog.WriteException("Application_WindowSelectionChange", ex);
            }
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon();
        }

        // Toggles the active window's pane; routing through EnsurePaneFor also
        // recovers a window that somehow never got a pane, instead of no-opping.
        public void TogglePane()
        {
            try
            {
                PaneEntry entry = EnsurePaneFor(this.Application.ActiveWindow);
                if (entry != null) entry.Visible = !entry.Visible;
            }
            catch { }
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}

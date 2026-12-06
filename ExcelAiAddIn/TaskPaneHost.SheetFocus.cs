using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAi.Shared;

namespace ExcelAiAddIn
{
    // A click on the worksheet while the pane's page holds keyboard focus leaves the focus in the pane, so typing goes
    // into the chat box (#116). A mouse hook on Excel's UI thread sees the click; once Excel has handled it, this puts
    // focus on the grid. See TaskPaneHost.SheetFocus.cs.md.
    public partial class TaskPaneHost
    {
        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);
        private HookProc _mouseProc;   // kept in a field so the delegate is not collected while hooked
        private IntPtr _mouseHook;
        private const int WH_MOUSE = 7, WM_LBUTTONDOWN = 0x0201, WM_LBUTTONUP = 0x0202;

        [StructLayout(LayoutKind.Sequential)] private struct Pt { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] private struct MouseHook { public Pt Pt; public IntPtr Hwnd; public uint HitTest; public IntPtr Extra; }
        [StructLayout(LayoutKind.Sequential)] private struct Rc { public int L, T, R, B; }
        [StructLayout(LayoutKind.Sequential)] private struct GuiInfo { public int Size, Flags; public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret; public Rc Rect; }

        [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr SetWindowsHookEx(int id, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool GetGUIThreadInfo(uint thread, ref GuiInfo info);
        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
        [DllImport("user32.dll")] private static extern IntPtr SetFocus(IntPtr hwnd);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int max);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool EnableWindow(IntPtr hwnd, bool enable);
        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr hwnd);

        private Timer _editWatch;
        // True from the moment focus is seen in the cell editor until focus is seen in another Excel window. Focus moving to the
        // pane does not end it: the cell stays open for editing until the user clicks a cell or presses Enter or Esc.
        private bool _cellBeingEdited;
        private IntPtr _editorHwnd;   // the cell editor's window, as last seen with keyboard focus
        private IntPtr _lastFocus;
        private string _selSheet, _selAddress, _selActive;   // the selection before the edit, see OnSelectionChanged
        private bool _committingEdit;
        private const byte VK_RETURN = 0x0D;
        private const uint KEYEVENTF_KEYUP = 2;
        [DllImport("user32.dll")] private static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        private const uint GA_ROOT = 2;

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_editWatch == null)
            {
                _editWatch = new Timer { Interval = 200 };
                _editWatch.Tick += (s, ev) => WatchEditMode();
                _editWatch.Start();
            }
            if (_mouseHook != IntPtr.Zero) return;
            _mouseProc = OnMouse;
            _mouseHook = SetWindowsHookEx(WH_MOUSE, _mouseProc, IntPtr.Zero, GetCurrentThreadId());
            if (_mouseHook == IntPtr.Zero) DebugLog.Write("sheet-focus: hook not installed, error " + Marshal.GetLastWin32Error());
        }

        protected override void OnHandleDestroyed(EventArgs e)
        {
            Unhook();
            base.OnHandleDestroyed(e);
        }

        protected override void Dispose(bool disposing)
        {
            Unhook();
            base.Dispose(disposing);
        }

        // #116: while a cell is in the in-cell editor ("EXCEL6"), Excel disables one of the pane's parent windows, so a click in
        // the pane does nothing until Enter or Esc. Excel only ever does this while editing, so this enables it again.
        // See TaskPaneHost.SheetFocus.cs.md.
        private void WatchEditMode()
        {
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                string cls = FocusClass(out bool inPane);
                if (cls == "EXCEL6") { _cellBeingEdited = true; _editorHwnd = _lastFocus; }
                else if (!inPane && cls != "(none)") _cellBeingEdited = false;
                if (cls != "EXCEL6")
                {
                    if (_selSheet == null && !_cellBeingEdited) RememberSelection();
                    return;
                }
                for (IntPtr w = Handle; GetParent(w) != IntPtr.Zero; w = GetParent(w))
                    if (!IsWindowEnabled(w)) { EnableWindow(w, true); DebugLog.Write("edit-watch: enabled a parent window of the pane that Excel disabled for cell editing"); }
            }
            catch (Exception ex) { DebugLog.WriteException("edit-watch", ex); }
        }

        // Nothing is remembered until the user first changes the selection, so read it once while no cell is being edited.
        private void RememberSelection()
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var cell = (Microsoft.Office.Interop.Excel.Range)app.ActiveCell;
                var sel = app.Selection as Microsoft.Office.Interop.Excel.Range;
                if (cell == null || sel == null) return;
                // ActiveCell belongs to the workbook in front; only seed from it when that is this pane's workbook.
                if (!ReferenceEquals(((Microsoft.Office.Interop.Excel.Worksheet)cell.Worksheet).Parent, _workbook) && ((Microsoft.Office.Interop.Excel.Workbook)((Microsoft.Office.Interop.Excel.Worksheet)cell.Worksheet).Parent).FullName != _workbook.FullName) return;
                _selSheet = ((Microsoft.Office.Interop.Excel.Worksheet)cell.Worksheet).Name;
                _selAddress = sel.Address;
                _selActive = cell.Address;
                // Warm up the COM calls RestoreSelection makes, so the first restore is not slowed by their first-call cost.
                var warm = (Microsoft.Office.Interop.Excel.Worksheet)_workbook.Worksheets[_selSheet];
                _ = warm.Range[_selActive].Address;
                // Select and Activate are the slow first calls; select what is already selected (nothing visibly changes).
                _committingEdit = true;
                try { warm.Range[_selAddress].Select(); warm.Range[_selActive].Activate(); }
                finally { _committingEdit = false; }
            }
            catch { /* Excel busy or a chart selected; try again on the next tick */ }
        }

        // A click in the pane while a cell is being edited ends the edit the way Enter does (what was typed is kept and the
        // selection moves down), so Excel is free again. Focus goes to the cell editor for the keypress, then back to the page.
        protected override void OnPaneClick()
        {
            if (!_cellBeingEdited || _editorHwnd == IntPtr.Zero || !IsWindow(_editorHwnd)) return;
            _cellBeingEdited = false;
            DebugLog.Write("edit-commit: click in the pane while a cell is being edited, pressing Enter in the cell");
            SetFocus(_editorHwnd);
            keybd_event(VK_RETURN, 0, 0, UIntPtr.Zero);
            keybd_event(VK_RETURN, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
            _committingEdit = true;
            var back = new Timer { Interval = 150 };
            back.Tick += (s, e) =>
            {
                back.Stop();
                back.Dispose();
                RestoreSelection();
                _committingEdit = false;
                FocusPage();
            };
            back.Start();
        }

        // Enter moved the selection down one row; put it back where it was before the edit.
        internal void RestoreSelection()
        {
            if (_selSheet == null || _selAddress == null) return;
            try
            {
                var sheet = (Microsoft.Office.Interop.Excel.Worksheet)_workbook.Worksheets[_selSheet];
                string now = null;
                try { now = ((Microsoft.Office.Interop.Excel.Range)Globals.ThisAddIn.Application.ActiveCell).Address; } catch { }
                if (now == _selActive) return;
                sheet.Activate();
                sheet.Range[_selAddress].Select();
                if (_selActive != null) sheet.Range[_selActive].Activate();
                DebugLog.Write("edit-commit: selected " + _selSheet + "!" + _selAddress + " (active " + _selActive + ") again; it was " + now);
            }
            catch (Exception ex) { DebugLog.WriteException("edit-commit: restoring the selection", ex); }
        }

        // Adds the "press Enter or Esc" hint to a tool result that Excel refused because a cell is being edited.
        internal ToolResult WithEditHint(ToolResult result)
        {
            result.Output = ExcelEditHint.Add(result.Output, _cellBeingEdited);
            return result;
        }

        private void Unhook()
        {
            if (_editWatch != null) { _editWatch.Stop(); _editWatch.Dispose(); _editWatch = null; }
            if (_objectCheck != null) { _objectCheck.Stop(); _objectCheck.Dispose(); _objectCheck = null; }
            if (_mouseHook == IntPtr.Zero) return;
            UnhookWindowsHookEx(_mouseHook);
            _mouseHook = IntPtr.Zero;
        }

        private string FocusClass(out bool inPane)
        {
            var gui = new GuiInfo { Size = Marshal.SizeOf(typeof(GuiInfo)) };
            inPane = false;
            if (!GetGUIThreadInfo(GetCurrentThreadId(), ref gui) || gui.Focus == IntPtr.Zero) return "(none)";
            inPane = IsChild(Handle, gui.Focus);
            _lastFocus = gui.Focus;
            var name = new StringBuilder(64);
            GetClassName(gui.Focus, name, name.Capacity);
            return name.ToString();
        }

        // Runs on Excel's UI thread before Excel handles the click, so it only decides; the focus change is posted to
        // run after Excel is done. Never throws: an exception in a hook procedure would reach Excel.
        private IntPtr OnMouse(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                // Only a message taken from the queue starts anything, never a peek (FocusReturn.HookMessageIsNew).
                if (FocusReturn.HookMessageIsNew(code) && (int)wParam == WM_LBUTTONUP && IsHandleCreated)
                {
                    // A chart or shape is selected by a click on the grid, and Excel raises no event for it (#126). Only the
                    // release is used and the check runs a moment later: Excel tracks the mouse between press and release, and a
                    // COM call made then can interrupt a click or drag. Only the pane of the window that was clicked reacts.
                    IntPtr up = Marshal.PtrToStructure<MouseHook>(lParam).Hwnd;
                    var upName = new StringBuilder(64);
                    GetClassName(up, upName, upName.Capacity);
                    if (FocusReturn.ReleaseOnGrid(code, true, upName.ToString()) && !_objectCheckPosted && GetAncestor(up, GA_ROOT) == GetAncestor(Handle, GA_ROOT))
                    {
                        _objectCheckPosted = true;
                        BeginInvoke(new Action(ScheduleObjectCheck));
                    }
                }
                else if (FocusReturn.HookMessageIsNew(code) && (int)wParam == WM_LBUTTONDOWN && IsHandleCreated)
                {
                    IntPtr target = Marshal.PtrToStructure<MouseHook>(lParam).Hwnd;
                    var name = new StringBuilder(64);
                    GetClassName(target, name, name.Capacity);
                    var gui = new GuiInfo { Size = Marshal.SizeOf(typeof(GuiInfo)) };
                    bool paneHasFocus = GetGUIThreadInfo(GetCurrentThreadId(), ref gui) && gui.Focus != IntPtr.Zero && IsChild(Handle, gui.Focus);
                    if (FocusReturn.ClickShouldMoveFocusToSheet(name.ToString(), paneHasFocus))
                        BeginInvoke(new Action(() =>
                        {
                            DebugLog.Write("sheet-focus: click on the grid while the pane had focus, focusing the grid");
                            SetFocus(target);
                        }));
                }
            }
            catch (Exception ex) { DebugLog.WriteException("sheet-focus", ex); }
            return CallNextHookEx(_mouseHook, code, wParam, lParam);
        }
    }
}

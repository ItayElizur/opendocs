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
        private const int WH_MOUSE = 7, WM_LBUTTONDOWN = 0x0201;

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
                if (cls != "EXCEL6") return;
                for (IntPtr w = Handle; GetParent(w) != IntPtr.Zero; w = GetParent(w))
                    if (!IsWindowEnabled(w)) { EnableWindow(w, true); DebugLog.Write("edit-watch: enabled a parent window of the pane that Excel disabled for cell editing"); }
            }
            catch (Exception ex) { DebugLog.WriteException("edit-watch", ex); }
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
                FocusPage();
                // Excel may finish the Enter after this, so check once more a little later and select again if it moved.
                var again = new Timer { Interval = 300 };
                again.Tick += (s2, e2) => { again.Stop(); again.Dispose(); RestoreSelection(); _committingEdit = false; };
                again.Start();
            };
            back.Start();
        }

        // Enter moved the selection down one row; put it back where it was before the edit.
        private void RestoreSelection()
        {
            if (_selSheet == null || _selAddress == null) { DebugLog.Write("edit-commit: no selection remembered, not restoring"); return; }
            try
            {
                var sheet = (Microsoft.Office.Interop.Excel.Worksheet)_workbook.Worksheets[_selSheet];
                string now = null;
                try { now = ((Microsoft.Office.Interop.Excel.Range)Globals.ThisAddIn.Application.ActiveCell).Address; } catch { }
                if (now == _selActive) { DebugLog.Write("edit-commit: the active cell is already " + now); return; }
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
                if (code >= 0 && (int)wParam == WM_LBUTTONDOWN && IsHandleCreated)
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

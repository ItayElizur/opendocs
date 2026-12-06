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

        // Focus changes on Excel's UI thread only (not other programs, not the pane's own browser process). Excel disables
        // the pane's parent window slightly after focus reaches the cell editor, so a short one-shot timer checks again.
        private delegate void WinEventProc(IntPtr hook, uint evt, IntPtr hwnd, int idObject, int idChild, uint thread, uint time);
        private WinEventProc _focusProc;   // kept in a field so the delegate is not collected while hooked
        private IntPtr _focusHook;
        private Timer _editRecheck;
        private const uint EVENT_OBJECT_FOCUS = 0x8005, WINEVENT_OUTOFCONTEXT = 0;
        [DllImport("user32.dll")] private static extern IntPtr SetWinEventHook(uint min, uint max, IntPtr module, WinEventProc proc, uint process, uint thread, uint flags);
        [DllImport("user32.dll")] private static extern bool UnhookWinEvent(IntPtr hook);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentProcessId();
        // True from the moment focus is seen in the cell editor until focus is seen in another Excel window. Focus moving to the
        // pane does not end it: the cell stays open for editing until the user clicks a cell or presses Enter or Esc.
        private bool _cellBeingEdited;

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_focusHook == IntPtr.Zero)
            {
                _focusProc = OnFocusChanged;
                _focusHook = SetWinEventHook(EVENT_OBJECT_FOCUS, EVENT_OBJECT_FOCUS, IntPtr.Zero, _focusProc, GetCurrentProcessId(), GetCurrentThreadId(), WINEVENT_OUTOFCONTEXT);
                if (_focusHook == IntPtr.Zero) DebugLog.Write("edit-watch: focus hook not installed");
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
        private void OnFocusChanged(IntPtr hook, uint evt, IntPtr hwnd, int idObject, int idChild, uint thread, uint time)
        {
            WatchEditMode();
            if (!_cellBeingEdited || IsDisposed || !IsHandleCreated) return;
            if (_editRecheck == null)
            {
                _editRecheck = new Timer { Interval = 100 };
                _editRecheck.Tick += (s, e) => { _editRecheck.Stop(); WatchEditMode(); };
            }
            _editRecheck.Stop();
            _editRecheck.Start();
        }

        private void WatchEditMode()
        {
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                string cls = FocusClass(out bool inPane);
                if (cls == "EXCEL6") _cellBeingEdited = true;
                else if (!inPane && cls != "(none)") _cellBeingEdited = false;
                if (cls != "EXCEL6") return;
                for (IntPtr w = Handle; GetParent(w) != IntPtr.Zero; w = GetParent(w))
                    if (!IsWindowEnabled(w)) { EnableWindow(w, true); DebugLog.Write("edit-watch: enabled a parent window of the pane that Excel disabled for cell editing"); }
            }
            catch (Exception ex) { DebugLog.WriteException("edit-watch", ex); }
        }

        // Adds the "press Enter or Esc" hint to a tool result that Excel refused because a cell is being edited.
        internal ToolResult WithEditHint(ToolResult result)
        {
            result.Output = ExcelEditHint.Add(result.Output, _cellBeingEdited);
            return result;
        }

        private void Unhook()
        {
            if (_editRecheck != null) { _editRecheck.Stop(); _editRecheck.Dispose(); _editRecheck = null; }
            if (_focusHook != IntPtr.Zero) { UnhookWinEvent(_focusHook); _focusHook = IntPtr.Zero; }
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

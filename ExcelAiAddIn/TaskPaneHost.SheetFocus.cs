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

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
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

        private void Unhook()
        {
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

        // #116: with a cell open in Excel's in-cell editor ("EXCEL6"), a click in the pane may leave keyboard focus in the
        // editor until Enter or Esc. After the click, this logs where focus is; if it is still in the editor it asks the page
        // for focus once and logs again. Whether Excel gives it up is not known; the log says. See TaskPaneHost.SheetFocus.cs.md.
        protected override void OnPaneClick()
        {
            var timer = new Timer { Interval = 120 };
            timer.Tick += (s, e) =>
            {
                timer.Stop();
                timer.Dispose();
                try
                {
                    string cls = FocusClass(out bool inPane);
                    DebugLog.Write("pane-click: focus is in " + cls + " (in pane: " + inPane + ")");
                    if (inPane || cls != "EXCEL6") return;
                    FocusPage();
                    var again = new Timer { Interval = 150 };
                    again.Tick += (s2, e2) =>
                    {
                        again.Stop();
                        again.Dispose();
                        string after = FocusClass(out bool nowInPane);
                        DebugLog.Write("pane-click: after asking the page for focus, focus is in " + after + " (in pane: " + nowInPane + ")");
                    };
                    again.Start();
                }
                catch (Exception ex) { DebugLog.WriteException("pane-click", ex); }
            };
            timer.Start();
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

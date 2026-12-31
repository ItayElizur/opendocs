using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OfficeAi.Shared;

namespace WordAiAddIn
{
    // PROTOTYPE: the chat pane without Office's title bar and border - a borderless form made a child of the Word
    // window, with Word's document area narrowed to make room. Off unless OPENDOCS_FRAMELESS_PANE=1.
    // NOT VERIFIED AGAINST LIVE WORD. See FramelessPane.cs.md.
    internal sealed class FramelessPane : IDisposable
    {
        public static readonly bool Enabled = Environment.GetEnvironmentVariable("OPENDOCS_FRAMELESS_PANE") == "1";

        private const int PaneWidthAt96Dpi = 420, MinPaneWidthAt96Dpi = 280, GripWidthAt96Dpi = 5;

        // The width the user dragged the pane to, in device pixels; 0 = the default. Static so every window starts there.
        // shortcut: kept only while Word runs, not saved across restarts; persist it if the prototype ships.
        private static int _userWidth;

        private readonly IntPtr _word;
        private readonly IntPtr _documentArea;
        private readonly Form _form;
        private readonly Timer _layoutTimer;
        private Rectangle _full;      // the document area as Word last laid it out
        private Rectangle _narrowed;  // what we shrank it to; empty while we have not
        private bool _visible;

        /// <summary>Null when this window has no document area to dock beside; the caller then uses a normal task pane.</summary>
        public static FramelessPane TryCreate(int wordHwnd, Control content)
        {
            IntPtr word = new IntPtr(wordHwnd);
            IntPtr documentArea = FindWindowEx(word, IntPtr.Zero, "_WwF", null);
            return documentArea == IntPtr.Zero ? null : new FramelessPane(word, documentArea, content);
        }

        private FramelessPane(IntPtr word, IntPtr documentArea, Control content)
        {
            _word = word;
            _documentArea = documentArea;
            _form = new Form { FormBorderStyle = FormBorderStyle.None, ShowInTaskbar = false, StartPosition = FormStartPosition.Manual };
            content.Dock = DockStyle.Fill;
            _form.Controls.Add(content);
            AddGrip();

            // A child window, not a popup: it then moves, minimizes and closes with the Word window.
            long style = GetWindowLong(_form.Handle, GWL_STYLE);
            SetWindowLong(_form.Handle, GWL_STYLE, unchecked((int)((style & ~WS_POPUP) | WS_CHILD | WS_CLIPSIBLINGS)));
            SetParent(_form.Handle, _word);

            // Word re-lays out its document area on resize, ribbon collapse and its own panes, with no event for it.
            _layoutTimer = new Timer { Interval = 100 };
            _layoutTimer.Tick += (s, e) => Layout();
        }

        public bool Visible
        {
            get { return _visible; }
            set
            {
                _visible = value;
                if (value)
                {
                    Layout();
                    _form.Show();
                    _layoutTimer.Start();
                }
                else
                {
                    _layoutTimer.Stop();
                    _form.Hide();
                    Restore();
                }
            }
        }

        private void Layout()
        {
            try
            {
                Rectangle current;
                if (!TryGetDocumentArea(out current)) return;
                // Only the right edge is compared: if Word adjusts what we set, shrinking again would compound every tick.
                if (!_narrowed.IsEmpty && current.Right == _narrowed.Right)
                {
                    // Moved or resized with our width left in place (ribbon, left-side pane): the pane follows.
                    if (current == _narrowed) return;
                    _full = Rectangle.FromLTRB(current.Left, current.Top, _full.Right, current.Bottom);
                    _narrowed = current;
                    PlaceForm(current.Right, current.Top, _full.Right - current.Right, current.Height);
                    return;
                }

                _full = current;
                uint dpi = GetDpiForWindow(_word);
                int width = ClampWidth(_userWidth > 0 ? _userWidth : (int)(PaneWidthAt96Dpi * (dpi == 0 ? 96 : dpi) / 96), current.Width);
                _narrowed = new Rectangle(current.X, current.Y, current.Width - width, current.Height);
                MoveWindow(_documentArea, _narrowed.X, _narrowed.Y, _narrowed.Width, _narrowed.Height, true);
                PlaceForm(_narrowed.Right, current.Y, width, current.Height);
            }
            catch (Exception ex) { DebugLog.WriteException("FramelessPane.Layout", ex); }
        }

        private void PlaceForm(int x, int y, int width, int height)
        {
            SetWindowPos(_form.Handle, HWND_TOP, x, y, width, height, SWP_NOACTIVATE);
        }

        private int ClampWidth(int width, int areaWidth)
        {
            uint dpi = GetDpiForWindow(_word);
            int min = (int)(MinPaneWidthAt96Dpi * (dpi == 0 ? 96 : dpi) / 96);
            return Math.Max(Math.Min(width, areaWidth * 7 / 10), Math.Min(min, areaWidth / 2));
        }

        // A strip on the pane's left edge to drag. The pane has no border of its own, so this is its resize handle.
        private void AddGrip()
        {
            uint dpi = GetDpiForWindow(_word);
            var grip = new Grip(OfficeTheme.ReadEffectiveTheme() == "dark") { Dock = DockStyle.Left, Width = (int)(GripWidthAt96Dpi * (dpi == 0 ? 96 : dpi) / 96), Cursor = Cursors.SizeWE };
            bool dragging = false;
            grip.MouseEnter += (s, e) => grip.Hot = true;
            grip.MouseLeave += (s, e) => { if (!dragging) grip.Hot = false; };
            grip.MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) { dragging = true; grip.Capture = true; } };
            // Capture lost without a MouseUp (Alt-Tab, a dialog): end the drag, or the next pass over the strip would resize the pane.
            grip.MouseCaptureChanged += (s, e) => { if (!grip.Capture) { dragging = false; grip.Hot = false; } };
            grip.MouseUp += (s, e) => { dragging = false; grip.Capture = false; grip.Hot = grip.ClientRectangle.Contains(e.Location); };
            grip.MouseMove += (s, e) =>
            {
                if (!dragging || _narrowed.IsEmpty) return;
                try
                {
                    // The pane's right edge is fixed; its width is the distance from the pointer to that edge.
                    // In the Word window's client coordinates, like _full (the form's own Left is not reliable once re-parented).
                    var pointer = new RECT { Left = Cursor.Position.X, Top = Cursor.Position.Y, Right = Cursor.Position.X, Bottom = Cursor.Position.Y };
                    MapWindowPoints(IntPtr.Zero, _word, ref pointer, 2);
                    SetWidth(_full.Right - pointer.Left);
                }
                catch (Exception ex) { DebugLog.WriteException("FramelessPane.Drag", ex); }
            };
            _form.Controls.Add(grip);
        }

        // The pane's left edge and drag handle: the pane's own background with a thin hairline, so it reads as the pane's edge
        // rather than a bar. Pointing at it (or dragging) lights it in the accent colour with a small grab pill. It sits beside
        // the web view, not over it, so the page cannot draw it; the colours follow Office's theme, which is the page's default.
        private sealed class Grip : Panel
        {
            private readonly Color _back, _line, _accent;
            private bool _hot;

            public Grip(bool dark)
            {
                _back = dark ? Color.FromArgb(0x1e, 0x1e, 0x1e) : Color.White;
                _line = dark ? Color.FromArgb(0x66, 0x66, 0x66) : Color.FromArgb(0xa0, 0xa5, 0xad);
                _accent = dark ? Color.FromArgb(0x4a, 0x9e, 0xff) : Color.FromArgb(0x18, 0x5a, 0xbd);
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            }

            public bool Hot { get { return _hot; } set { if (_hot != value) { _hot = value; Invalidate(); } } }

            protected override void OnPaint(PaintEventArgs e)
            {
                if (Width <= 0 || Height <= 0) return;
                var g = e.Graphics;
                using (var back = new SolidBrush(_back)) g.FillRectangle(back, ClientRectangle);
                int line = _hot ? Math.Max(2, Width / 2) : 1;
                using (var edge = new SolidBrush(_hot ? _accent : _line)) g.FillRectangle(edge, 0, 0, line, Height);
                if (!_hot) return;
                int pillW = Math.Max(2, Width / 3), pillH = Math.Min(Height, Math.Max(24, Width * 6));
                using (var pill = new SolidBrush(_accent)) g.FillRectangle(pill, Width - pillW - 1, (Height - pillH) / 2, pillW, pillH);
            }
        }

        private void SetWidth(int width)
        {
            width = ClampWidth(width, _full.Width);
            _userWidth = width;
            _narrowed = new Rectangle(_narrowed.X, _narrowed.Y, _full.Right - width - _narrowed.X, _narrowed.Height);
            MoveWindow(_documentArea, _narrowed.X, _narrowed.Y, _narrowed.Width, _narrowed.Height, true);
            PlaceForm(_narrowed.Right, _narrowed.Y, width, _narrowed.Height);
        }

        // Gives Word its width back, unless it has already re-laid out by itself.
        private void Restore()
        {
            Rectangle current;
            if (!_narrowed.IsEmpty && TryGetDocumentArea(out current) && current.Right == _narrowed.Right)
                MoveWindow(_documentArea, _full.X, _full.Y, _full.Width, _full.Height, true);
            _narrowed = Rectangle.Empty;
        }

        // In the Word window's client coordinates. Two points at once, so a right-to-left (mirrored) window comes out right.
        private bool TryGetDocumentArea(out Rectangle area)
        {
            area = Rectangle.Empty;
            RECT r;
            if (!GetWindowRect(_documentArea, out r)) return false;
            MapWindowPoints(IntPtr.Zero, _word, ref r, 2);
            area = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
            return area.Width > 0 && area.Height > 0;
        }

        public void Dispose()
        {
            try { Visible = false; }
            catch (Exception ex) { DebugLog.WriteException("FramelessPane.Dispose", ex); }
            _layoutTimer.Dispose();
            _form.Dispose();
        }

        private const int GWL_STYLE = -16;
        private const long WS_POPUP = 0x80000000L, WS_CHILD = 0x40000000L, WS_CLIPSIBLINGS = 0x04000000L;
        private const uint SWP_NOACTIVATE = 0x0010;
        private static readonly IntPtr HWND_TOP = IntPtr.Zero;

        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string className, string title);
        [DllImport("user32.dll")] private static extern IntPtr SetParent(IntPtr child, IntPtr parent);
        [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr hwnd, int index);
        [DllImport("user32.dll")] private static extern int SetWindowLong(IntPtr hwnd, int index, int value);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out RECT rect);
        [DllImport("user32.dll")] private static extern int MapWindowPoints(IntPtr from, IntPtr to, ref RECT rect, int points);
        [DllImport("user32.dll")] private static extern bool MoveWindow(IntPtr hwnd, int x, int y, int width, int height, bool repaint);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
    }
}

using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>
    /// The small box at the selected cells: what should Claude do with them? Excel has nothing for this, so it is a window of its own
    /// that belongs to the window of Excel. It runs on a thread of its own: there every key works as in any other program, while Excel
    /// keeps some keys for itself in a window on its own thread, and the user can type on while Excel is busy.
    /// </summary>
    sealed class QuoteBox : Form
    {
        const int Wide = 300, Gap = 8, MostLines = 6;  // in pixels on a screen at 100%
        static readonly Color Ink = Color.FromArgb(0x14, 0x14, 0x13), Grey = Color.FromArgb(0x6E, 0x6C, 0x65), Clay = Color.FromArgb(0xC6, 0x61, 0x3F), DarkClay = Color.FromArgb(0xA8, 0x4B, 0x2B), Line = Color.FromArgb(0xB9, 0xB5, 0xA7);
        static readonly IntPtr EachScreen = (IntPtr)(-4);  // real pixels, also with two screens of a different scale
        static QuoteBox open;

        readonly Action<string, bool> give;
        readonly Rectangle cells, room;
        readonly float scale;
        readonly Words words;
        readonly Label name;
        readonly Key close, now, add;
        readonly DateTime since = DateTime.UtcNow;
        string typed = "";  // read by Excel's thread
        int given;

        // ---------- on Excel's thread ----------

        /// <summary>give: what the user typed and whether it goes to Claude at once. Null: nothing was asked. Called once, on another thread.</summary>
        public static void Show(Excel.Application app, Excel.Range selected, string name, Action<string, bool> give)
        {
            var owner = (IntPtr)app.ActiveWindow.Hwnd;
            var was = Dpi(EachScreen);
            Rectangle cells, room;
            float scale;
            try
            {
                GetWindowRect(owner, out Box w);
                room = Rectangle.Intersect(Rectangle.FromLTRB(w.L, w.T, w.R, w.B), Screen.FromHandle(owner).WorkingArea);
                cells = Seen(app, selected) ?? new Rectangle(room.Right, room.Bottom, 0, 0);
                using (var g = Graphics.FromHwnd(owner)) scale = Scale(owner, g);
            }
            finally { Dpi(was); }
            Open(owner, cells, room, scale, name, CountOf(selected), give);
        }

        internal static void Open(IntPtr owner, Rectangle cells, Rectangle room, float scale, string name, string count, Action<string, bool> give)
        {
            var thread = new Thread(() =>
            {
                try
                {
                    Dpi(EachScreen);
                    using (var box = new QuoteBox(cells, room, scale, name, count, give))
                    {
                        open = box;
                        box.Show(new ExcelWindow { Handle = owner });
                        box.Activate();
                        Application.Run(box);
                    }
                }
                catch (Exception e) { Log.Write(e, "quote"); give("", false); }  // without the box: the request is typed in the pane
            }) { IsBackground = true, Name = "Quote" };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }

        /// <summary>Close the box. keep: what was typed goes to the chat.</summary>
        public static void End(bool keep = false)
        {
            var box = open;
            if (box == null) return;
            if (keep && box.typed.Trim() != "") box.Give(box.typed, false);
            try { box.BeginInvoke(new Action(box.Close)); } catch (InvalidOperationException) { }  // it is closing already
        }

        public static string Named(string sheet, object[] areas) => (Regex.IsMatch(sheet, @"^[\p{L}_][\p{L}\p{N}_.]*$") ? sheet : "'" + sheet.Replace("'", "''") + "'") + "!" + string.Join(", ", areas);

        static string CountOf(Excel.Range r)
        {
            double n = Convert.ToDouble((object)r.CountLarge);
            return n == 1 ? "1 cell" : n.ToString("N0", CultureInfo.GetCultureInfo("en-US")) + " cells";
        }

        /// <summary>The part of these cells that is on the screen, in pixels. With frozen rows or columns the window has more than one part.</summary>
        static Rectangle? Seen(Excel.Application app, Excel.Range selected)
        {
            Rectangle? all = null;
            var parts = app.ActiveWindow.Panes;
            var last = selected.Areas[selected.Areas.Count];  // the cells that were selected last
            for (int i = 1; i <= parts.Count; i++)
            {
                var part = parts[i];
                var r = app.Intersect(part.VisibleRange, last);
                if (r == null) continue;
                double left = Convert.ToDouble((object)r.Left), top = Convert.ToDouble((object)r.Top), right = left + Convert.ToDouble((object)r.Width), bottom = top + Convert.ToDouble((object)r.Height);
                var here = Rectangle.FromLTRB(part.PointsToScreenPixelsX((int)left), part.PointsToScreenPixelsY((int)top), part.PointsToScreenPixelsX((int)right), part.PointsToScreenPixelsY((int)bottom));
                all = all == null ? here : Rectangle.Union(all.Value, here);
            }
            return all;
        }

        /// <summary>Below the last cell, with the right sides in line. Without room there above the cells, and else over them.</summary>
        internal static Point Where(Rectangle cells, Size box, Rectangle room, int gap)
        {
            int y = cells.Bottom + gap;
            if (y + box.Height > room.Bottom) y = cells.Top - gap - box.Height;
            if (y < room.Top) y = Math.Min(cells.Bottom, room.Bottom) - gap - box.Height;
            return new Point(Math.Max(room.Left, Math.Min(cells.Right, room.Right) - box.Width), Math.Max(room.Top, y));
        }

        // ---------- the window ----------

        QuoteBox(Rectangle cells, Rectangle room, float scale, string name, string count, Action<string, bool> give)
        {
            this.cells = cells; this.room = room; this.scale = scale; this.give = give;
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            KeyPreview = true;
            BackColor = Color.White;
            ForeColor = Ink;
            Text = AccessibleName = "Quote to Claude";
            Font = Letters(13);
            words = new Words { Hint = "What should Claude do with these cells?", HintColor = Grey, Multiline = true, AcceptsReturn = true, BorderStyle = BorderStyle.None, ForeColor = Ink, Font = Font, AccessibleName = "What should Claude do with " + name + "?", TabIndex = 0 };
            add = new Key { Text = "Add to chat", Main = true, BackColor = Clay, ForeColor = Color.White, Font = Font, TabIndex = 1 };
            now = new Key { Text = "Send now", BackColor = Color.White, ForeColor = Color.FromArgb(0x4A, 0x49, 0x45), Font = Letters(12, FontStyle.Underline), TabIndex = 2 };
            close = new Key { Cross = true, BackColor = Color.White, ForeColor = Grey, AccessibleName = "Close", TabIndex = 3 };
            this.name = new Label { Text = name, ForeColor = DarkClay, Font = Letters(12), AutoEllipsis = true, UseMnemonic = false, TextAlign = ContentAlignment.MiddleLeft };
            var many = new Label { Text = count, ForeColor = Grey, Font = Letters(12), UseMnemonic = false, TextAlign = ContentAlignment.MiddleLeft };
            Controls.AddRange(new Control[] { words, add, now, close, this.name, many });

            int row = Px(24), side = Px(12), end = Px(Wide) - Px(8);
            close.SetBounds(end - row, Px(8), row, row);
            int count_ = TextRenderer.MeasureText(count, many.Font).Width, name_ = Math.Min(TextRenderer.MeasureText(name, this.name.Font).Width, end - row - side - count_);
            this.name.SetBounds(side - Px(3), Px(8), name_, row);  // a label has an empty edge of 3 pixels
            many.SetBounds(this.name.Right, Px(8), count_, row);
            words.SetBounds(side, Px(38), end - Px(4) - side, 0);
            add.Size = new Size(TextRenderer.MeasureText(add.Text, add.Font).Width + Px(20), Px(32));
            now.Size = new Size(TextRenderer.MeasureText(now.Text, now.Font).Width + Px(4), Px(24));

            add.Click += (s, e) => Done(false);
            now.Click += (s, e) => Done(true);
            close.Click += (s, e) => Close();
            words.TextChanged += (s, e) => { typed = words.Text; Arrange(); };
            words.KeyDown += (s, e) =>
            {
                if (e.KeyCode != Keys.Enter || e.Shift) return;
                e.SuppressKeyPress = true;
                Done(e.Control);
            };
            Arrange();
        }

        int Px(int size) => (int)Math.Round(size * scale);
        Font Letters(int size, FontStyle style = FontStyle.Regular) => new Font("Segoe UI", Px(size), style, GraphicsUnit.Pixel);

        /// <summary>The box grows with the text, from two lines to six.</summary>
        void Arrange()
        {
            int lines = Math.Max(2, Math.Min(MostLines, words.IsHandleCreated ? (int)SendMessage(words.Handle, 0xBA, IntPtr.Zero, IntPtr.Zero) : 2));  // EM_GETLINECOUNT
            words.Height = lines * words.Font.Height + 1;
            int top = words.Bottom + Px(8), end = Px(Wide) - Px(8);
            add.Location = new Point(end - add.Width, top);
            now.Location = new Point(Px(7), top + (add.Height - now.Height) / 2);
            var size = new Size(Px(Wide), add.Bottom + Px(8));
            Bounds = new Rectangle(Where(cells, size, room, Px(Gap)), size);
            Invalidate();
        }

        void Done(bool send) { Give(words.Text.Trim(), send); Close(); }

        void Give(string text, bool send) { if (Interlocked.Exchange(ref given, 1) == 0) give(text, send); }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int round = 2, line = Line.R | Line.G << 8 | Line.B << 16;
                DwmSetWindowAttribute(Handle, 33, ref round, 4);  // from Windows 11 on: round corners, and the line around them
                DwmSetWindowAttribute(Handle, 34, ref line, 4);
            }
            catch (Exception) { }
        }

        protected override CreateParams CreateParams
        {
            get { var p = base.CreateParams; p.ClassStyle |= 0x20000; p.ExStyle |= 0x80; return p; }  // a shadow, and not in Alt+Tab
        }

        protected override void OnShown(EventArgs e) { base.OnShown(e); SendMessage(words.Handle, 0xD3, (IntPtr)3, IntPtr.Zero); Arrange(); words.Focus(); }  // EM_SETMARGINS: the text starts where the hint does

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (var pen = new Pen(Line)) e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);  // Windows says yes to its own line on a virtual computer too, and draws none
        }

        protected override bool ProcessCmdKey(ref Message m, Keys keys)
        {
            if (keys != Keys.Escape) return base.ProcessCmdKey(ref m, keys);
            Close();
            return true;
        }

        /// <summary>A click elsewhere closes an empty box. One with text waits. Excel itself can also take the keyboard back just after the menu closed.</summary>
        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (typed.Trim() != "" || given != 0) return;
            if (GetAsyncKeyState(1) < 0 || GetAsyncKeyState(2) < 0) Close();  // the click itself is for another thread, so MouseButtons does not know it yet
            else if (DateTime.UtcNow - since < TimeSpan.FromSeconds(2)) BeginInvoke(new Action(() => { if (OursInFront()) Activate(); }));
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (open == this) open = null;
            Give(null, false);
            base.OnFormClosed(e);
        }

        static bool OursInFront()
        {
            GetWindowThreadProcessId(GetForegroundWindow(), out int process);
            return process == System.Diagnostics.Process.GetCurrentProcess().Id;
        }

        // ---------- Windows ----------
        sealed class ExcelWindow : IWin32Window { public IntPtr Handle { get; set; } }
        [StructLayout(LayoutKind.Sequential)] struct Box { public int L, T, R, B; }
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window, out Box box);
        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr window, int message, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr window, out int process);
        [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] static extern uint GetDpiForWindow(IntPtr window);
        [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr window, int what, ref int value, int size);

        static IntPtr Dpi(IntPtr context) { try { return context == IntPtr.Zero ? context : SetThreadDpiAwarenessContext(context); } catch (EntryPointNotFoundException) { return IntPtr.Zero; } }  // an older Windows
        static float Scale(IntPtr window, Graphics g) { try { return GetDpiForWindow(window) / 96f; } catch (EntryPointNotFoundException) { return g.DpiX / 96f; } }

        /// <summary>A text box with a hint: Windows only gives one to a box of a single line.</summary>
        sealed class Words : TextBox
        {
            public string Hint;
            public Color HintColor;
            bool composing;  // letters of a language that needs more than one key are there before they are text

            protected override void WndProc(ref Message m)
            {
                if (m.Msg == 0x10D || m.Msg == 0x10E) { composing = m.Msg == 0x10D; Invalidate(); }
                base.WndProc(ref m);
                if (m.Msg == 0xF && TextLength == 0 && !composing) using (var g = CreateGraphics()) TextRenderer.DrawText(g, Hint, Font, ClientRectangle, HintColor, BackColor, TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            }

            protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); if (TextLength < 2) Invalidate(); }
        }

        sealed class Key : Button
        {
            public bool Main, Cross;

            public Key() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true); Cursor = Cursors.Hand; }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.Clear(Parent.BackColor);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                bool over = ClientRectangle.Contains(PointToClient(Cursor.Position));
                using (var shape = Round(new RectangleF(1, 1, Width - 3, Height - 3), Height / 4f))
                {
                    if (Main) using (var fill = new SolidBrush(over ? DarkClay : BackColor)) g.FillPath(fill, shape);
                    else if (over && Cross) using (var fill = new SolidBrush(Color.FromArgb(0xF0, 0xEE, 0xE6))) g.FillPath(fill, shape);
                    if (Focused) using (var pen = new Pen(Main ? Ink : Clay, Math.Max(1.5f, Height / 20f))) g.DrawPath(pen, shape);
                }
                if (Cross) using (var pen = new Pen(ForeColor, Height / 18f)) { float a = Width * .34f, b = Width - a; g.DrawLine(pen, a, a, b, b); g.DrawLine(pen, a, b, b, a); }
                else TextRenderer.DrawText(g, Text, Font, ClientRectangle, ForeColor, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }

            protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); Invalidate(); }
            protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); Invalidate(); }

            static GraphicsPath Round(RectangleF r, float edge)
            {
                var p = new GraphicsPath();
                p.AddArc(r.Left, r.Top, edge * 2, edge * 2, 180, 90); p.AddArc(r.Right - edge * 2, r.Top, edge * 2, edge * 2, 270, 90);
                p.AddArc(r.Right - edge * 2, r.Bottom - edge * 2, edge * 2, edge * 2, 0, 90); p.AddArc(r.Left, r.Bottom - edge * 2, edge * 2, edge * 2, 90, 90);
                p.CloseFigure();
                return p;
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ClaudeXDatabricks
{
    /// <summary>Uses the box as a user does, with real keys and clicks. One line for each difference; the pictures go to the folder in the first argument.</summary>
    static class Program
    {
        static readonly List<string> given = new List<string>();
        static string pictures;
        static Form sheet;
        static IntPtr owner;
        static int bad, checks;

        [STAThread]
        static int Main(string[] args)
        {
            pictures = args[0];
            Directory.CreateDirectory(pictures);
            SetProcessDPIAware();
            sheet = new Form { Text = "Sales report.xlsx - Excel", StartPosition = FormStartPosition.Manual, Bounds = new Rectangle(40, 40, 900, 640), BackColor = Color.White };
            var cell = new TextBox { Bounds = new Rectangle(10, 10, 200, 24) };  // what has the keyboard in Excel
            sheet.Controls.Add(cell);
            sheet.Shown += (s, e) => { owner = sheet.Handle; new Thread(() => { try { Go(cell); } catch (Exception x) { Console.WriteLine("stopped: " + x); bad++; } sheet.BeginInvoke(new Action(sheet.Close)); }) { IsBackground = true }.Start(); };
            Application.Run(sheet);
            Console.WriteLine(bad == 0 ? $"ALL PASS {checks} checks" : $"{bad} FAILED");
            return bad == 0 ? 0 : 1;
        }

        static void Go(TextBox cell)
        {
            // where it goes: below the cells, above them near the bottom, over them when they fill the screen, and inside the window at the left
            var room = new Rectangle(0, 0, 1000, 800); var size = new Size(300, 130);
            Is("below", QuoteBox.Where(new Rectangle(400, 100, 200, 100), size, room, 8), new Point(300, 208));
            Is("above", QuoteBox.Where(new Rectangle(400, 640, 200, 100), size, room, 8), new Point(300, 502));
            Is("over", QuoteBox.Where(new Rectangle(400, 0, 200, 800), size, room, 8), new Point(300, 662));
            Is("at the left", QuoteBox.Where(new Rectangle(0, 100, 60, 100), size, room, 8), new Point(0, 208));
            Is("beyond the right side", QuoteBox.Where(new Rectangle(900, 100, 400, 100), size, room, 8), new Point(700, 208));
            Is("nothing of it on the screen", QuoteBox.Where(new Rectangle(1000, 800, 0, 0), size, room, 8), new Point(700, 662));
            Is("names", QuoteBox.Named("Summary", new object[] { "E2:E7" }) + " " + QuoteBox.Named("P&L T11", new object[] { "A2", "C2" }) + " " + QuoteBox.Named("Tổng", new object[] { "A:A" }), "Summary!E2:E7 'P&L T11'!A2, C2 Tổng!A:A");

            foreach (float scale in new[] { 1f, 1.5f, 2f })
            {
                Open(scale); Shoot("empty-" + scale * 100); Type("Which channels fell by more than 10%?"); Shoot("text-" + scale * 100); Keys("{ESC}"); Closed();
                Is("Esc asks nothing, " + scale, Told(), "none");
            }
            var before = Open(); Type("one"); Keys("+{ENTER}"); Type("two"); Keys("+{ENTER}"); Type("three"); Keys("+{ENTER}"); Type("four"); Shoot("four-lines");
            Is("it grows", Box().Height > before.Height && Box().Top == before.Top, true); Keys("{ENTER}"); Closed(); Is("Enter gives it to the chat", Told(), "add: one|two|three|four");
            Is("the keyboard is back in the sheet", (bool)sheet.Invoke(new Func<bool>(() => sheet.ContainsFocus)), true);
            Open(); Type("now"); Keys("^{ENTER}"); Closed(); Is("Ctrl+Enter sends it", Told(), "send: now");
            Open(); Keys("{ENTER}"); Closed(); Is("without a request", Told(), "add: ");
            Open(); Type("by keyboard"); Keys("{TAB}"); Shoot("on-the-button"); Keys(" "); Closed(); Is("Tab and Space", Told(), "add: by keyboard");
            Open(); Type("x"); Keys("{TAB}{TAB} "); Closed(); Is("Send now", Told(), "send: x");
            Open(); Type("copy me"); Keys("^a^c{RIGHT}^v"); Keys("{ENTER}"); Closed(); Is("copy and paste", Told(), "add: copy mecopy me");

            var r = Open(); Click(r.Left + 40, r.Bottom + 60); Closed(); Is("a click elsewhere closes an empty box", Told(), "none");
            r = Open(); Type("keep"); Click(r.Left + 40, r.Bottom + 60); Thread.Sleep(300); Is("with text it waits", Box().Width > 0, true);
            QuoteBox.End(true); Closed(); Is("the next Quote takes it along", Told(), "add: keep");
            r = Open(); sheet.Invoke(new Action(() => { sheet.Activate(); cell.Focus(); })); Thread.Sleep(400); Type("still here"); Keys("{ENTER}"); Closed(); Is("Excel took the keyboard back for a moment", Told(), "add: still here");
            r = Open(); QuoteBox.End(); Closed(); Is("Excel closes", Told(), "none");
        }

        static Rectangle Open(float scale = 1)
        {
            given.Clear();
            var area = sheet.RectangleToScreen(sheet.ClientRectangle);
            QuoteBox.Open(owner, new Rectangle(area.Left + 420, area.Top + 80, 180, 120), area, scale, "Summary!E2:E7", "6 cells", (t, send) => { lock (given) given.Add(t == null ? "none" : (send ? "send: " : "add: ") + t.Replace("\r\n", "|")); });
            for (int i = 0; i < 100 && Box().Width == 0; i++) Thread.Sleep(30);
            Thread.Sleep(250);
            return Box();
        }

        static Rectangle Box()
        {
            IntPtr w = FindWindow(null, "Quote to Claude");
            return w != IntPtr.Zero && IsWindowVisible(w) && GetWindowRect(w, out Edges e) ? Rectangle.FromLTRB(e.L, e.T, e.R, e.B) : Rectangle.Empty;
        }

        static void Closed() { for (int i = 0; i < 100 && Box().Width > 0; i++) Thread.Sleep(30); Thread.Sleep(120); Is("it is closed", Box().Width, 0); }
        static string Told() { lock (given) return string.Join(" / ", given); }
        static void Keys(string keys) { SendKeys.SendWait(keys); Thread.Sleep(80); }
        static void Type(string text) => Keys(text.Replace("%", "{%}").Replace("+", "{+}"));
        static void Click(int x, int y) { SetCursorPos(x, y); mouse_event(2, 0, 0, 0, IntPtr.Zero); Thread.Sleep(60); mouse_event(4, 0, 0, 0, IntPtr.Zero); Thread.Sleep(120); }

        static void Is(string what, object got, object want)
        {
            checks++;
            if (Equals(got, want)) return;
            bad++;
            Console.WriteLine($"{what}:\n  got  {got}\n  want {want}");
        }

        static void Shoot(string name)
        {
            Thread.Sleep(120);
            var r = Box(); r.Inflate(24, 24);
            using (var image = new Bitmap(r.Width, r.Height)) { using (var g = Graphics.FromImage(image)) g.CopyFromScreen(r.Location, Point.Empty, r.Size); image.Save(Path.Combine(pictures, name + ".png")); }
        }

        [StructLayout(LayoutKind.Sequential)] struct Edges { public int L, T, R, B; }
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindow(string kind, string title);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window, out Edges e);
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] static extern void mouse_event(int what, int x, int y, int data, IntPtr extra);
    }
}

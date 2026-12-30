using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;

namespace ClaudeXDatabricks
{
    /// <summary>A message of Windows for a user who works in another window: Claude is done, or it needs an answer. The button of Excel in the taskbar lights up until they come back.</summary>
    static class Notice
    {
        static NotifyIcon icon;  // one at a time
        static Timer end;

        /// <summary>open: what a click on the message does, after the window of Excel has come to the front.</summary>
        public static void Show(IntPtr excel, string title, string text, Action open)
        {
            if (GetAncestor(GetForegroundWindow(), 3) == excel) return;  // 3: the window that owns it, for a dialog or the box at the cells. The user sees the pane
            var flash = new Flashing { Size = Marshal.SizeOf(typeof(Flashing)), Window = excel, What = 2 | 12, Times = int.MaxValue };  // in the taskbar, until the window is in front
            FlashWindowEx(ref flash);
            Clear();
            using (var image = new Bitmap(Assembly.GetExecutingAssembly().GetManifestResourceStream("icon-64.png")))
            using (var small = new Bitmap(image, 32, 32))
                icon = new NotifyIcon { Icon = Icon.FromHandle(small.GetHicon()), Text = "Claude x Databricks", Visible = true };
            void Come(object sender, EventArgs e) => Pane.Guard(() => { Clear(); if (IsIconic(excel)) ShowWindow(excel, 9); SetForegroundWindow(excel); open(); });
            icon.BalloonTipClicked += Come;
            icon.Click += Come;
            icon.ShowBalloonTip(10000, Cut(title, 60), Cut(text, 200), ToolTipIcon.None);
            end = new Timer { Interval = 60000 };
            end.Tick += (s, e) => Clear();
            end.Start();
        }

        public static void Clear()
        {
            end?.Dispose(); end = null;
            if (icon == null) return;
            var handle = icon.Icon.Handle;
            icon.Visible = false; icon.Dispose(); icon = null;
            DestroyIcon(handle);
        }

        static string Cut(string s, int most) => string.IsNullOrEmpty(s) ? " " : s.Length <= most ? s : s.Substring(0, most - 1) + "…";

        [StructLayout(LayoutKind.Sequential)] struct Flashing { public int Size; public IntPtr Window; public int What, Times, Every; }
        [DllImport("user32.dll")] static extern bool FlashWindowEx(ref Flashing f);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr window, int which);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr window, int how);
        [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr icon);
    }
}

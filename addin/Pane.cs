using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Excel = Microsoft.Office.Interop.Excel;
using Timer = System.Windows.Forms.Timer;

namespace ClaudeXDatabricks
{
    /// <summary>The task pane of one Excel window: shows the page of the assistant and lets it talk to Excel.</summary>
    [ComVisible(true)]
    public sealed class Pane : UserControl, IHost
    {
        static readonly Color Paper = Color.FromArgb(0xFA, 0xF9, 0xF5);
        static Task<CoreWebView2Environment> browser;  // one for all panes of this Excel

        readonly int window;
        readonly Panel cover = new Panel { Dock = DockStyle.Fill, BackColor = Paper, Padding = new Padding(24) };
        readonly Label note = new Label { Dock = DockStyle.Top, AutoSize = false, Height = 200, TextAlign = ContentAlignment.BottomLeft, Font = new Font("Segoe UI", 10F), ForeColor = Color.FromArgb(0x3D, 0x3D, 0x3A) };
        readonly LinkLabel again = new LinkLabel { Dock = DockStyle.Top, Height = 40, Text = "Try again", TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10F), LinkColor = Color.FromArgb(0xC9, 0x64, 0x42), Visible = false };
        readonly Bridge bridge;
        readonly Focus focus;
        WebView2 web;
        bool opened, ready;
        readonly Queue<Action> then = new Queue<Action>();  // what the page hears as soon as it is there

        internal CustomTaskPane Task { get; set; }  // Excel's side of this pane: visible, width

        internal Pane(int window)
        {
            this.window = window;
            bridge = new Bridge(this);
            focus = new Focus(this);
            BackColor = Paper;
            cover.Controls.Add(again); cover.Controls.Add(note);  // the last one is on top
            Controls.Add(cover);
            again.LinkClicked += (s, e) => Open();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            focus.Watch();
            if (opened) return;
            opened = true;
            BeginInvoke(new Action(Open));
        }

        protected override void OnHandleDestroyed(EventArgs e)
        {
            focus.Stop();
            if (!RecreatingHandle)  // the window was closed: end the page, and with it its chat
            {
                Panes.Closed(window);
                web?.Dispose();
                web = null;
            }
            base.OnHandleDestroyed(e);
        }

        void Say(string text, bool failed = false)
        {
            note.Text = text;
            again.Visible = failed;
            cover.Visible = true;
            cover.BringToFront();
        }

        async void Open()
        {
            try
            {
                UseThisThread();
                Say("Starting the assistant…");
                var page = web == null ? MakePage() : System.Threading.Tasks.Task.CompletedTask;
                string wrong = await System.Threading.Tasks.Task.Run(() => Server.Start());
                await page;
                if (IsDisposed || web == null) return;
                if (wrong != null) { Say(wrong, true); return; }
                web.CoreWebView2.Navigate(Server.Address);
            }
            catch (WebView2RuntimeNotFoundException) { Say("Microsoft Edge WebView2 is not on this computer. Install “Evergreen Bootstrapper” from developer.microsoft.com/microsoft-edge/webview2, then try again.", true); }
            catch (Exception e)
            {
                Log.Write(e, "open");
                browser = null;
                if (!IsDisposed) Say("The pane could not open. " + e.Message, true);
            }
        }

        /// <summary>What follows an "await" must run on Excel's thread again. Windows Forms forgets this after a message box.</summary>
        static void UseThisThread()
        {
            if (!(SynchronizationContext.Current is WindowsFormsSynchronizationContext)) SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
        }

        static Task<CoreWebView2Environment> Browser()
        {
            if (browser != null) return browser;
            string loader = Path.Combine(Server.Root ?? "", "addin", Environment.Is64BitProcess ? "x64" : "x86");
            try { CoreWebView2Environment.SetLoaderDllFolderPath(loader); } catch (InvalidOperationException) { }  // already loaded
            return browser = CoreWebView2Environment.CreateAsync(null, Path.Combine(Log.Folder, "WebView2"), new CoreWebView2EnvironmentOptions { Language = "en-US" });
        }

        async Task MakePage()
        {
            var view = new WebView2 { Dock = DockStyle.Fill, DefaultBackgroundColor = Paper };
            web = view;
            Controls.Add(view);
            cover.BringToFront();
            await view.EnsureCoreWebView2Async(await Browser());
            var core = view.CoreWebView2;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.IsSwipeNavigationEnabled = false;
            core.WebMessageReceived += (s, e) => Guard(() => { if (Server.Owns(e.Source)) Hear(e.TryGetWebMessageAsString()); });
            core.NavigationStarting += (s, e) => Guard(() =>
            {
                if (Server.Owns(e.Uri)) { bridge.Forget(); ready = false; } else { e.Cancel = true; Outside(e.Uri); }
            });
            core.NewWindowRequested += (s, e) => Guard(() => { e.Handled = true; Outside(e.Uri); });
            core.NavigationCompleted += (s, e) => Guard(() =>
            {
                if (e.IsSuccess) cover.Visible = false;
                else if (e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled) Say("The assistant did not answer (" + e.WebErrorStatus + ").", true);
            });
            core.ProcessFailed += (s, e) => Guard(() =>
            {
                if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessExited) core.Reload();
                else if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited) BeginInvoke(new Action(() =>
                {
                    Controls.Remove(view); view.Dispose();
                    if (web == view) { web = null; browser = null; }
                    Say("The pane stopped working.", true);
                }));
            });
        }

        void Hear(string message)
        {
            if (message == "ready") { ready = true; while (then.Count > 0) then.Dequeue()(); }
            else if (message == "start") Open();  // the page lost the assistant
            else bridge.Receive(message);
        }

        /// <summary>Tell the page that something happened in Excel.</summary>
        internal void Tell(string what) { if (ready) bridge.Tell(what); }

        /// <summary>What the user chose on the ribbon, in the right-click menu or in the box at the cells: tell the page, as soon as it is there.</summary>
        internal void Then(string what, Dictionary<string, object> more = null)
        {
            if (ready) bridge.Tell(what, more); else then.Enqueue(() => bridge.Tell(what, more));
        }

        internal void ToPage() => web?.Focus();
        internal void ToCells() => focus.ToCells((IntPtr)window);

        static void Outside(string address)
        {
            if (Uri.TryCreate(address, UriKind.Absolute, out Uri u) && (u.Scheme == "http" || u.Scheme == "https")) Process.Start(u.AbsoluteUri);
        }

        internal static void Guard(Action work)
        {
            try { UseThisThread(); work(); } catch (Exception e) { Log.Write(e); }
        }

        // ---------- for the bridge ----------
        Excel.Application IHost.App => (Excel.Application)ExcelDnaUtil.Application;
        int IHost.Window => window;
        void IHost.Post(string json) => web?.CoreWebView2?.PostWebMessageAsString(json);

        bool IHost.Editing()
        {
            XlCall.FmlaInfo f = default;
            return XlCall.PenHelper(XlCall.xlGetFmlaInfo, ref f) != 0 || f.wPointMode != XlCall.xlModeReady;
        }

        void IHost.Notify(string title, string text) => Notice.Show((IntPtr)window, title, text, () => { Task.Visible = true; ToPage(); });

        void IHost.Later(Action work)
        {
            var t = new Timer { Interval = 200 };
            t.Tick += (s, e) => { t.Dispose(); Guard(work); };
            t.Start();
        }
    }

    /// <summary>
    /// Two things that go wrong between Excel and a web page in a task pane (Microsoft: WebView2Feedback issue 951):
    /// after a click in the page, a click on a cell leaves the keyboard in the page, so what the user types goes into the chat;
    /// and while a cell is being edited, Excel switches off a window around the page, so the page takes no clicks.
    /// </summary>
    sealed class Focus
    {
        const int MouseHook = 7, LeftDown = 0x201;
        delegate IntPtr HookProc(int code, IntPtr message, IntPtr info);
        [StructLayout(LayoutKind.Sequential)] struct MouseInfo { public int X, Y; public IntPtr Window; public uint HitTest; public IntPtr Extra; }
        [StructLayout(LayoutKind.Sequential)] struct ThreadInfo { public int Size, Flags; public IntPtr Active, Focus, Capture, Menu, Moving, Caret; public int L, T, R, B; }
        [DllImport("user32.dll", SetLastError = true)] static extern IntPtr SetWindowsHookEx(int kind, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr message, IntPtr info);
        [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint thread, ref ThreadInfo info);
        [DllImport("user32.dll")] static extern bool IsChild(IntPtr parent, IntPtr child);
        [DllImport("user32.dll")] static extern IntPtr SetFocus(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string kind, string title);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder name, int size);
        [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
        [DllImport("user32.dll")] static extern bool EnableWindow(IntPtr window, bool on);
        [DllImport("user32.dll")] static extern IntPtr GetParent(IntPtr window);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();

        readonly Pane pane;
        readonly HookProc proc;  // kept here, or .NET would clean it up while Windows still uses it
        readonly Timer timer = new Timer { Interval = 200 };
        IntPtr hook;
        int width;

        public Focus(Pane pane)
        {
            this.pane = pane;
            proc = OnMouse;
            timer.Tick += (s, e) => Pane.Guard(Look);
        }

        public void Watch()
        {
            if (hook == IntPtr.Zero) hook = SetWindowsHookEx(MouseHook, proc, IntPtr.Zero, GetCurrentThreadId());
            timer.Start();
        }

        public void Stop()
        {
            timer.Stop();
            if (hook != IntPtr.Zero) UnhookWindowsHookEx(hook);
            hook = IntPtr.Zero;
        }

        static IntPtr Focused()
        {
            var i = new ThreadInfo { Size = Marshal.SizeOf(typeof(ThreadInfo)) };
            return GetGUIThreadInfo(GetCurrentThreadId(), ref i) ? i.Focus : IntPtr.Zero;
        }

        /// <summary>The keyboard goes back to the cells of this Excel window.</summary>
        public void ToCells(IntPtr excel)
        {
            IntPtr cells = FindWindowEx(FindWindowEx(excel, IntPtr.Zero, "XLDESK", null), IntPtr.Zero, "EXCEL7", null);
            if (cells != IntPtr.Zero) SetFocus(cells);
        }

        static string Kind(IntPtr w) { var name = new StringBuilder(32); GetClassName(w, name, name.Capacity); return name.ToString(); }

        /// <summary>Windows calls this before Excel sees a click. It must be quick and may not throw.</summary>
        IntPtr OnMouse(int code, IntPtr message, IntPtr info)
        {
            try
            {
                if (code == 0 && (int)message == LeftDown && pane.IsHandleCreated)
                {
                    IntPtr clicked = Marshal.PtrToStructure<MouseInfo>(info).Window;
                    if (Kind(clicked) == "EXCEL7" && IsChild(pane.Handle, Focused())) pane.BeginInvoke(new Action(() => SetFocus(clicked)));  // EXCEL7: the cells
                }
            }
            catch (Exception e) { Log.Write(e, "mouse"); }
            return CallNextHookEx(hook, code, message, info);
        }

        void Look()
        {
            if (!pane.IsHandleCreated) return;
            if (Kind(Focused()) == "EXCEL6")  // a cell is being edited
                for (IntPtr w = pane.Handle; w != IntPtr.Zero; w = GetParent(w)) if (!IsWindowEnabled(w)) EnableWindow(w, true);
            if (pane.Width != width) { width = pane.Width; Panes.Resized(pane); }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    public sealed class AddIn : IExcelAddIn
    {
        public void AutoOpen() { }  // nothing to do until the user opens the pane, so Excel starts as fast as before
        public void AutoClose() { QuoteBox.End(); Pane.Guard(Notice.Clear); Pane.Guard(Panes.StopListening); }
    }

    /// <summary>The buttons on the Home tab and in the right-click menu of cells (Ribbon.xml).</summary>
    [ComVisible(true)]
    public sealed class Ribbon : ExcelRibbon
    {
        static Stream File(string name) => Assembly.GetExecutingAssembly().GetManifestResourceStream(name);

        public override string GetCustomUI(string id)
        {
            using (var r = new StreamReader(File("Ribbon.xml"))) return r.ReadToEnd();
        }

        /// <summary>The logo has a drawing of its own for small sizes. The button is 32 pixels and a line in a menu 16, more on a screen that enlarges.</summary>
        public Bitmap GetIcon(IRibbonControl c)
        {
            using (var screen = Graphics.FromHwnd(IntPtr.Zero))
            {
                float size = (c.Id == "agentOpen" ? 32 : 16) * screen.DpiX / 96;
                using (var s = File(size > 32 ? "icon-64.png" : size > 16 ? "icon-32.png" : "icon-16.png")) return new Bitmap(s);
            }
        }

        public void OnOpen(IRibbonControl c) => Panes.Open();
        public void OnTables(IRibbonControl c) => Panes.Open("tables");
        public void OnSettings(IRibbonControl c) => Panes.Open("settings");
        public void OnQuote(IRibbonControl c) => Panes.Quote();
    }

    public static class Commands
    {
        [ExcelCommand(Name = "Claude_x_Databricks_Quote", ShortCut = "^%q")]  // Ctrl+Alt+Q
        public static void Quote() => Panes.Quote();
    }

    /// <summary>Every Excel window has its own pane, made when the user opens it for the first time.</summary>
    static class Panes
    {
        const string Title = "Claude x Databricks";
        static readonly Dictionary<int, Pane> all = new Dictionary<int, Pane>();
        static Excel.Application listening;

        /// <summary>then: what the page does next, one of the events in bridge.js.</summary>
        public static void Open(string then = null) => Show(pane =>
        {
            if (then == null) return;
            pane.Then(then);
            pane.ToPage();
        });

        /// <summary>
        /// A small box at the selected cells asks what Claude should do with them (Quote.cs). The pane opens too, so that the user
        /// sees where it goes, and the assistant starts while they type. When no cells are selected, the pane says so.
        /// </summary>
        public static void Quote() => Show(pane =>
        {
            QuoteBox.End(true);  // what was typed for an earlier range goes to the chat first
            var app = (Excel.Application)ExcelDnaUtil.Application;
            if (!(app.Selection is Excel.Range cells)) { pane.Then("quote"); return; }
            var areas = cells.Areas.Cast<Excel.Range>().Select(a => (object)a.Address[false, false, Excel.XlReferenceStyle.xlA1]).ToArray();
            string sheet = cells.Worksheet.Name;
            pane.BeginInvoke(new Action(() => Pane.Guard(() =>  // not now: the menu has to close, and the pane takes its place beside the cells
                QuoteBox.Show(app, cells, QuoteBox.Named(sheet, areas), (text, send) => pane.BeginInvoke(new Action(() => Pane.Guard(() =>
                {
                    if (text != null) pane.Then("quote", new Dictionary<string, object> { ["sheet"] = sheet, ["areas"] = areas, ["text"] = text, ["send"] = send });
                    pane.ToCells();
                })))))));
        });

        static void Show(Action<Pane> then) => Bridge.InEnglish<object>(() =>
        {
            try
            {
                var window = ((Excel.Application)ExcelDnaUtil.Application).ActiveWindow;
                if (window == null) { Say("Open a workbook first. A file in Protected View works after you press Enable Editing."); return null; }
                var pane = Of(window);
                if (pane == null) { Say("Excel could not make the pane. Windows does not let this account write to HKEY_CURRENT_USER\\Software\\Classes; ask IT about that."); return null; }
                pane.Task.Visible = true;
                then(pane);
            }
            catch (Exception e) { Log.Write(e, "ribbon"); Say("The pane could not open. " + e.Message); }
            return null;
        });

        static void Say(string text) => MessageBox.Show(text, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);

        static Pane Of(Excel.Window window)
        {
            int id = window.Hwnd;
            if (all.TryGetValue(id, out Pane old))
                try { bool there = old.Task.Visible; return old; }
                catch (COMException) { all.Remove(id); }  // that window was closed, and Windows gave its number to a new one
            var pane = new Pane(id);
            pane.Task = CustomTaskPaneFactory.CreateCustomTaskPane((object)pane, Title, window);
            if (pane.Task == null) return null;
            all[id] = pane;
            pane.Task.Width = Registry.GetValue(Server.Registry, "Width", null) is int w && w > 100 ? w : 400;
            Listen();
            return pane;
        }

        public static void Closed(int window) => all.Remove(window);

        /// <summary>The next pane gets the width the user dragged this one to.</summary>
        public static void Resized(Pane p)
        {
            if (p.Task != null && p.Task.Visible) Registry.SetValue(Server.Registry, "Width", p.Task.Width);
        }

        static void Listen()
        {
            if (listening != null) return;
            listening = (Excel.Application)ExcelDnaUtil.Application;
            listening.SheetSelectionChange += OnSelection;
            listening.SheetActivate += OnSheet;
        }

        public static void StopListening()
        {
            if (listening == null) return;
            listening.SheetSelectionChange -= OnSelection;
            listening.SheetActivate -= OnSheet;
            listening = null;
        }

        static void OnSelection(object sheet, Excel.Range cells) => Changed();
        static void OnSheet(object sheet) => Changed();
        static void Changed() => Pane.Guard(() => { foreach (var p in all.Values.ToList()) p.Tell("selection"); });
    }
}

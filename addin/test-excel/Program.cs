using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>As addin/test/Program.cs, but on an Excel of its own that nobody sees. The Excel of the user is not touched.</summary>
    static class Program
    {
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out int process);

        sealed class Host : IHost
        {
            public readonly Queue<Action> Next = new Queue<Action>();
            public Excel.Application App { get; } = new Excel.Application();
            public int Window { get; set; }
            public bool Editing() => false;
            public void Post(string json) => Console.WriteLine(json);
            public void Later(Action work) { Thread.Sleep(200); Next.Enqueue(work); }
            public void Notify(string title, string text) { }
        }

        /// <summary>Another workbook, for the sheets that are copied from it: closed, open, password, 1904 or deep (Notes is hidden for good).</summary>
        static void Budget(dynamic app, string how, string file)
        {
            foreach (dynamic old in app.Workbooks) if (old.Name == Path.GetFileName(file)) { old.Close(false); break; }
            File.Delete(file);
            dynamic b = app.Workbooks.Add(-4167), none = Type.Missing;
            b.Date1904 = how == "1904";
            foreach (string name in new[] { "Calc", "Rates", "Notes" }) b.Worksheets.Add(none, b.Worksheets[b.Worksheets.Count]).Name = name;
            dynamic plan = b.Worksheets[1], calc = b.Worksheets["Calc"], rates = b.Worksheets["Rates"];
            plan.Name = "Plan";
            plan.Range["A1:B4"].Value2 = new object[,] { { "Store", "Amount" }, { "A", 10 }, { "B", 20 }, { "C", 30 } };
            plan.ListObjects.Add(1, plan.Range["A1:B4"], none, 1).Name = "Sales";
            rates.Range["A1:B2"].Value2 = new object[,] { { "Tax", 0.1 }, { "Rate", 5 } };
            b.Names.Add("Tax", "=0.1"); b.Names.Add("Vat", "=0.08"); b.Names.Add("Amounts", "=Plan!$B$2:$B$4");
            string[] formulas = { "=SUM(Plan!B2:B4)", "=SUM(Sales[Amount])", "=Rates!B2*2", "=Tax*10", "=Vat*100", "=SUM(Amounts)" };
            for (int i = 0; i < formulas.Length; i++) calc.Cells[i + 1, 1].Formula = formulas[i];
            calc.Range["A1"].Font.Bold = true; calc.Range["A1"].Interior.Color = 65535; calc.Columns[1].ColumnWidth = 31;
            calc.Range["A2"].FormatConditions.Add(2, none, "=Rates!$B$2>0");
            calc.Range["C1"].Validation.Add(3, 1, 1, "=Rates!$A$1:$A$2");
            calc.ChartObjects().Add(200, 10, 300, 200).Chart.SetSourceData(plan.Range["A1:B4"]);
            b.Worksheets["Notes"].Visible = how == "deep" ? 2 : 0;
            b.SaveAs(file, 51, how == "password" ? "secret" : none);
            if (how != "open") b.Close(false);
        }

        [STAThread]
        static void Main(string[] args)
        {
            Console.OutputEncoding = Console.InputEncoding = new UTF8Encoding(false);
            var host = new Host();
            GetWindowThreadProcessId((IntPtr)host.App.Hwnd, out int process);
            string file = Path.Combine(Path.GetTempPath(), "claude-test-" + process, "Sales pack Nov-26.xlsx");
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(file));
                if (args.Length > 0) { host.App.UseSystemSeparators = false; host.App.DecimalSeparator = ","; host.App.ThousandsSeparator = "."; }  // as in much of the world
                var book = host.App.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                var first = (Excel.Worksheet)(object)book.Worksheets[1];
                first.Name = "Data";
                ((Excel.Worksheet)(object)book.Worksheets.Add(Type.Missing, first, Type.Missing, Type.Missing)).Name = "Report";
                first.Activate();
                book.SaveAs(file, Excel.XlFileFormat.xlOpenXMLWorkbook, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Excel.XlSaveAsAccessMode.xlNoChange, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                host.Window = book.Windows[1].Hwnd;
                var bridge = new Bridge(host);
                for (string line; (line = Console.ReadLine()) != null;)
                {
                    if (line.Length > 0 && line[0] == '{') bridge.Receive(line);
                    else if (line.StartsWith("!budget ")) { string[] words = line.Split(new[] { ' ' }, 3); Budget(host.App, words[1], words[2]); book.Windows[1].Activate(); }
                    while (host.Next.Count > 0) host.Next.Dequeue()();
                    if (host.App.ActiveWindow.SelectedSheets.Count > 1) { Console.Error.WriteLine("Several sheets are selected together after " + line.Substring(0, Math.Min(300, line.Length))); Environment.ExitCode = 3; }
                }
                book.Close(false, Type.Missing, Type.Missing);
            }
            finally
            {
                if (args.Length > 0) host.App.UseSystemSeparators = true;
                host.App.DisplayAlerts = false;
                host.App.Quit();
                Marshal.FinalReleaseComObject(host.App);
                GC.Collect(); GC.WaitForPendingFinalizers();
                try { var p = Process.GetProcessById(process); if (!p.WaitForExit(5000)) p.Kill(); } catch (Exception e) when (e is ArgumentException || e is System.ComponentModel.Win32Exception) { }  // this Excel is ours
                Directory.Delete(Path.GetDirectoryName(file), true);
            }
        }
    }

    static class Log
    {
        public static void Write(Exception e, string where = "") => Console.Error.WriteLine(where + ": " + e);
    }
}

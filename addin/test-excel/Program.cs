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
            public int Window => App.ActiveWindow.Hwnd;
            public bool Editing() => false;
            public void Post(string json) => Console.WriteLine(json);
            public void Later(Action work) { Thread.Sleep(200); Next.Enqueue(work); }
            public void Notify(string title, string text) { }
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
                var bridge = new Bridge(host);
                for (string line; (line = Console.ReadLine()) != null;)
                {
                    if (line.Length > 0 && line[0] == '{') bridge.Receive(line);
                    while (host.Next.Count > 0) host.Next.Dequeue()();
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

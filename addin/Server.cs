using System;
using System.Diagnostics;
using System.IO;
using System.Net.Sockets;
using System.Threading;
using ExcelDna.Integration;
using Microsoft.Win32;

namespace ClaudeXDatabricks
{
    /// <summary>The assistant: the local Python program (server/main.py) that runs Claude Code and Databricks and holds the page.</summary>
    static class Server
    {
        public const string Address = "http://localhost:47831/";
        public const string Registry = @"HKEY_CURRENT_USER\Software\Claude x Databricks";
        const int Port = 47831;
        static readonly object Turn = new object();

        /// <summary>The folder of the add-in. The installer also writes it down, for when only the .xll was copied somewhere else.</summary>
        public static readonly string Root = FindRoot();

        static string FindRoot()
        {
            for (var d = new FileInfo(ExcelDnaUtil.XllPath).Directory; d != null; d = d.Parent) if (File.Exists(Main(d.FullName))) return d.FullName;
            var noted = Microsoft.Win32.Registry.GetValue(Registry, "Folder", null) as string;
            return noted != null && File.Exists(Main(noted)) ? noted : null;
        }

        static string Main(string folder) => Path.Combine(folder, "server", "main.py");

        /// <summary>Only this page may talk to Excel.</summary>
        public static bool Owns(string address) => Uri.TryCreate(address, UriKind.Absolute, out Uri u) && u.GetLeftPart(UriPartial.Authority) + "/" == Address;

        static bool Answers()
        {
            using (var c = new TcpClient())
                try { return c.BeginConnect("127.0.0.1", Port, null, null).AsyncWaitHandle.WaitOne(500) && c.Connected; }
                catch (SocketException) { return false; }
        }

        /// <summary>Starts the assistant when it is not running yet, and waits for it. Returns what went wrong, or null. Not on Excel's thread.</summary>
        public static string Start()
        {
            lock (Turn)
            {
                if (Answers()) return null;
                if (Root == null) return "The files of the add-in were not found. Open its folder and double-click Install, then try again.";
                string python = Path.Combine(Root, ".venv", "Scripts", "pythonw.exe");
                if (!File.Exists(python)) return "The assistant is not installed yet. Double-click Install in the folder " + Root + ", then try again.";
                Process p;
                try { p = Process.Start(new ProcessStartInfo(python, "\"" + Main(Root) + "\"") { WorkingDirectory = Root, UseShellExecute = false, CreateNoWindow = true }); }
                catch (Exception e)
                {
                    Log.Write(e);
                    return "Windows did not let Excel start the assistant (" + e.Message + "). Open “Claude x Databricks” from the Start menu, then try again.";
                }
                var clock = Stopwatch.StartNew();
                while (clock.Elapsed.TotalSeconds < 90)
                {
                    Thread.Sleep(250);
                    if (Answers()) return null;
                    if (p.HasExited) return "The assistant stopped while it was starting. The reason is in " + Path.Combine(Root, "server.log") + ".";
                }
                return "The assistant needs too long to start. Try again in a minute.";
            }
        }
    }
}

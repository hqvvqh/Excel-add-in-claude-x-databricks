using System;
using System.IO;

namespace ClaudeXDatabricks
{
    static class Log
    {
        /// <summary>Errors nobody expected, in %LOCALAPPDATA%\Claude x Databricks\addin.log.</summary>
        public static readonly string Folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Claude x Databricks");

        public static void Write(Exception e, string where = "")
        {
            try
            {
                Directory.CreateDirectory(Folder);
                string file = Path.Combine(Folder, "addin.log");
                if (File.Exists(file) && new FileInfo(file).Length > 1000000) File.Delete(file);
                File.AppendAllText(file, DateTime.Now.ToString("s") + " " + where + " " + e + Environment.NewLine);
            }
            catch (Exception) { }  // a log that cannot be written must not stop anything
        }
    }
}

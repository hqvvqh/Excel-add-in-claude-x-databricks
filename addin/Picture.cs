using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>A range or a chart as a PNG (base64), so that Claude can check how it looks.</summary>
    static class Picture
    {
        const int Widest = 2000;  // pixels

        public static string Of(Excel.ChartObject c)
        {
            string file = Path.Combine(Path.GetTempPath(), "claude-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                c.Chart.Export(file, "PNG", false);
                if (!File.Exists(file) || new FileInfo(file).Length == 0) throw new StepError("GeneralException", "Excel could not draw this chart. Open its sheet, then try again");
                return Convert.ToBase64String(File.ReadAllBytes(file));
            }
            finally { File.Delete(file); }
        }

        /// <summary>Excel only gives a picture of cells through the clipboard.</summary>
        public static string Of(Excel.Range r) => KeepClipboard(() =>
        {
            for (int i = 1; ; i++)
                try
                {
                    r.CopyPicture(Excel.XlPictureAppearance.xlScreen, Excel.XlCopyPictureFormat.xlBitmap);
                    using (var image = Clipboard.GetImage()) if (image != null) return Png(image);
                    throw new StepError("GeneralException", "Excel gave no picture of these cells");
                }
                catch (Exception) when (i < 5) { Thread.Sleep(100); }  // another program is using the clipboard
        });

        /// <summary>For work that needs the clipboard: what the user copied last is put back.</summary>
        public static T KeepClipboard<T>(Func<T> work)
        {
            var mine = Clipboard.GetDataObject();
            var keep = new DataObject();
            if (mine != null) foreach (string f in new[] { DataFormats.UnicodeText, DataFormats.Html, DataFormats.Rtf }) if (mine.GetData(f) is string text) keep.SetData(f, text);
            try { return work(); }
            finally
            {
                try { if (keep.GetFormats().Length > 0) Clipboard.SetDataObject(keep, true); else Clipboard.Clear(); }
                catch (ExternalException) { }
            }
        }

        static string Png(Image image)
        {
            using (var to = new MemoryStream())
            {
                if (image.Width <= Widest) image.Save(to, ImageFormat.Png);
                else using (var small = new Bitmap(image, Widest, image.Height * Widest / image.Width)) small.Save(to, ImageFormat.Png);
                return Convert.ToBase64String(to.ToArray());
            }
        }
    }
}

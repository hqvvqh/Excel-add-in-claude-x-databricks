using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>
    /// Slides in PowerPoint, from the charts and cells of this workbook. Nothing changes in the workbook. In the presentation slides are only
    /// added, or something is put on one; what is there already stays, and nothing is saved. PowerPoint itself is found at run time (dynamic).
    /// </summary>
    sealed partial class Steps
    {
        static readonly string[] SlideReads = { "slides.get", "slides.add", "slides.picture", "slides.remove" };  // none of them writes in Excel

        /// <summary>The PowerPoint that is open, or a new one: Windows never runs two. Tests put a made-up one here.</summary>
        public static Func<object> PowerPoint = () => Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application") ?? throw new StepError("NotFound", "PowerPoint is not on this computer"));
        public static Func<bool> PowerPointRuns = () => Process.GetProcessesByName("POWERPNT").Length > 0;

        const int Yes_ = -1, No_ = 0, TextToTheRight = 1, MostRows = 15, MostColumns = 8;  // a larger table is not readable on a slide, so it becomes a picture

        object Slides(string step, object[] a)
        {
            switch (step)
            {
                case "slides.get": return Shows();
                case "slides.add": return AddSlide((Dictionary<string, object>)a[0], a[1] == null ? null : Made<object>(a, 1));
                case "slides.picture": return SlidePicture(Show(PowerPoint(), (string)a[0], false).Slides.Item(Int(a, 1)));
                case "slides.remove": Remove((string)a[0], Int(a, 1), (object[])a[2]); return true;
            }
            return null;
        }

        /// <summary>The open presentations, without starting PowerPoint. The first one is in front.</summary>
        object Shows()
        {
            var all = new List<object>();
            if (!PowerPointRuns()) return all.ToArray();
            dynamic app = PowerPoint();
            string front = app.Windows.Count > 0 ? (string)app.ActivePresentation.Name : null;
            for (int i = 1; i <= app.Presentations.Count; i++)
            {
                dynamic show = app.Presentations.Item(i);
                var titles = new List<object>();
                for (int n = 1; n <= show.Slides.Count; n++) titles.Add(TitleOf(show.Slides.Item(n)));
                var one = new Dictionary<string, object> { ["name"] = (string)show.Name, ["titles"] = titles.ToArray() };
                if ((string)show.Name == front) all.Insert(0, one); else all.Add(one);
            }
            return all.ToArray();
        }

        static string TitleOf(dynamic slide) => (int)slide.Shapes.HasTitle != No_ ? (string)slide.Shapes.Title.TextFrame.TextRange.Text : "";

        /// <summary>The presentation with this name, or the one in front. fresh: a new one.</summary>
        static dynamic Show(dynamic app, string name, bool fresh)
        {
            app.Visible = Yes_;
            if (fresh) return app.Presentations.Add(Yes_);
            for (int i = 1; i <= app.Presentations.Count; i++) if (name != null && Same((string)app.Presentations.Item(i).Name, name)) return app.Presentations.Item(i);
            if (name != null) throw new StepError("ItemNotFound", "The presentation " + name + " is not open in PowerPoint");
            if (app.Presentations.Count > 0) return app.Windows.Count > 0 ? app.ActivePresentation : app.Presentations.Item(1);
            if (app.ProtectedViewWindows.Count > 0) throw new StepError("AccessDenied", "The presentation is in Protected View. Press Enable Editing in PowerPoint first");
            return app.Presentations.Add(Yes_);
        }

        /// <summary>want: title, text (lines), as (chart, table or picture), file, fresh, slide (a number: put it on that slide). item: a chart, cells or nothing.</summary>
        object AddSlide(Dictionary<string, object> want, object item)
        {
            dynamic show = Show(PowerPoint(), Text(want, "file"), Yes(want, "fresh"));
            bool own = !(want.TryGetValue("slide", out object on) && on != null);
            int count = show.Slides.Count;
            if (!own && (Num(on) < 1 || Num(on) > count)) throw new StepError("ItemNotFound", "There is no slide " + Num(on) + " in " + show.Name + ". It has " + count);
            dynamic slide = own ? show.Slides.AddSlide(count + 1, TitleOnly(show)) : show.Slides.Item((int)Num(on));
            int before = slide.Shapes.Count;
            var said = new Dictionary<string, object>();
            try
            {
                double wide = show.PageSetup.SlideWidth, high = show.PageSetup.SlideHeight, left = wide * .05, right = wide * .95, top = high * .05, bottom = high * .92;  // below that is the number of the slide
                if ((int)slide.Shapes.HasTitle != No_)
                {
                    dynamic title = slide.Shapes.Title;
                    if (own) title.TextFrame.TextRange.Text = Text(want, "title") ?? "";
                    left = title.Left; right = left + title.Width; top = title.Top + title.Height + high * .02;
                }
                var lines = want.TryGetValue("text", out object t) && t is object[] all ? all.Select(Say).ToArray() : new string[0];
                if (lines.Length > 0)
                {
                    double from = item == null ? left : left + (right - left) * .66;  // beside the chart
                    dynamic box = slide.Shapes.AddTextbox(TextToTheRight, (float)from, (float)top, (float)(right - from), (float)(bottom - top));
                    box.TextFrame.WordWrap = Yes_;
                    box.TextFrame.TextRange.Text = string.Join("\r", lines);
                    box.TextFrame.TextRange.Font.Size = item == null ? 20 : 16;
                    box.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 6;
                    if (item != null) right = from - wide * .02;
                }
                if (item != null) said["as"] = Place(slide, item, Text(want, "as"), left, top, right - left, bottom - top, said);
            }
            catch (Exception)
            {
                try { if (own) slide.Delete(); else while (slide.Shapes.Count > before) slide.Shapes.Item(slide.Shapes.Count).Delete(); } catch (Exception e) { Log.Write(e, "slides"); }
                throw;
            }
            var names = new List<object>();
            for (int i = before + 1; !own && i <= slide.Shapes.Count; i++) names.Add((string)slide.Shapes.Item(i).Name);
            said["file"] = (string)show.Name; said["slide"] = (int)slide.SlideIndex; said["id"] = (int)slide.SlideID; said["shapes"] = own ? null : names.ToArray();
            return said;
        }

        static bool Yes(Dictionary<string, object> o, string key) => o.TryGetValue(key, out object v) && true.Equals(v);

        /// <summary>The layout of this presentation with a title and nothing else to fill in, also when its template gives it another name.</summary>
        static dynamic TitleOnly(dynamic show)
        {
            dynamic layouts = show.SlideMaster.CustomLayouts, best = null;
            int least = int.MaxValue;
            for (int i = 1; i <= layouts.Count; i++)
            {
                dynamic holders = layouts.Item(i).Shapes.Placeholders;
                int others = 0; bool title = false;
                for (int n = 1; n <= holders.Count; n++)
                {
                    int kind = (int)holders.Item(n).PlaceholderFormat.Type;
                    if (kind == 1) title = true; else if (kind < 13 || kind > 16) others++;  // 13 to 16: number, header, footer and date
                }
                if (title && others < least) { least = others; best = layouts.Item(i); }
            }
            return best ?? layouts.Item(1);
        }

        string Place(dynamic slide, object item, string kind, double left, double top, double wide, double high, Dictionary<string, object> said)
        {
            var cells = item as Excel.Range; var chart = item as Excel.ChartObject;
            bool chosen = kind != null;
            kind = kind ?? (chart != null ? "chart" : cells.Rows.Count <= MostRows && cells.Columns.Count <= MostColumns ? "table" : "picture");
            dynamic made = null;
            if (kind == "chart" && chart != null)
            {
                made = Paste(slide, new Action(() => chart.Chart.ChartArea.Copy()));
                if ((int)made.HasChart != No_ && (bool)made.Chart.ChartData.IsLinked)  // if not, the whole workbook would travel inside the presentation
                {
                    made.LockAspectRatio = No_;
                    made.Left = (float)left; made.Top = (float)top; made.Width = (float)wide; made.Height = (float)high;
                    return kind;
                }
            }
            else if (kind == "table" && cells != null)
            {
                made = Paste(slide, new Action(() => cells.Copy(Skip)));
                app.CutCopyMode = 0;
                made.Width = (float)wide;
                if (chosen || (double)made.Height <= high) { made.Left = (float)left; made.Top = (float)top; if ((double)made.Height > high) said["too_high"] = true; return kind; }
            }
            if (made != null) made.Delete();
            string file = Path.Combine(Path.GetTempPath(), "claude-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                File.WriteAllBytes(file, Convert.FromBase64String(chart != null ? Picture.Of(chart) : Picture.Of(cells)));
                made = slide.Shapes.AddPicture(file, No_, Yes_, (float)left, (float)top);
            }
            finally { File.Delete(file); }
            double by = Math.Min(wide / (double)made.Width, high / (double)made.Height);
            made.LockAspectRatio = Yes_;
            made.Width = (float)((double)made.Width * by);
            made.Left = (float)(left + (wide - (double)made.Width) / 2); made.Top = (float)top;
            return "picture";
        }

        /// <summary>The clipboard is not always ready at once, and what the user copied last is put back.</summary>
        static dynamic Paste(dynamic slide, Action copy) => Picture.KeepClipboard<object>(() =>
        {
            for (int i = 1; ; i++)
                try { copy(); return slide.Shapes.Paste().Item(1); }
                catch (Exception) when (i < 8) { Thread.Sleep(150); }
        });

        static string SlidePicture(dynamic slide)
        {
            string file = Path.Combine(Path.GetTempPath(), "claude-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                slide.Export(file, "PNG", 1280, 720);
                return Convert.ToBase64String(File.ReadAllBytes(file));
            }
            finally { File.Delete(file); }
        }

        /// <summary>Undo: takes away the slide, or the shapes that were put on one.</summary>
        static void Remove(string file, int id, object[] shapes)
        {
            if (!PowerPointRuns()) throw new StepError("ItemNotFound", "The presentation is not open any more");
            dynamic slide;
            dynamic show = Show(PowerPoint(), file, false);
            try { slide = show.Slides.FindBySlideID(id); } catch (COMException e) when (!Bridge.IsBusy(e)) { throw new StepError("ItemNotFound", "This slide is not there any more"); }
            if (shapes == null) slide.Delete();
            else foreach (string name in shapes) slide.Shapes.Item(name).Delete();
        }
    }
}

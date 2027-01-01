using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ClaudeXDatabricks
{
    /// <summary>The steps for everything around the cells: sheets, rows and columns, sorting, rules, notes, pivot tables, shapes and printing.</summary>
    sealed partial class Steps
    {
        static readonly string[] MoreReads =
        {
            "entire.row", "shown", "page.get", "notes", "links", "rules", "validation.get", "pivots", "pivot", "pivot.get", "shapes", "shape", "shape.get",
        };

        object More(string step, object on, object[] a)
        {
            var ws = on as Excel.Worksheet; var r = on as Excel.Range; var t = on as Excel.ListObject; var p = on as Excel.PivotTable; var x = on as Excel.Shape;
            switch (step)
            {
                // ---------- workbook ----------
                case "name.set": book.Names.Add((string)a[0], a[1], Skip, Skip, Skip, Skip, Skip, Skip, Skip, Skip, Skip); return true;
                case "name.delete": Named((string)a[0]).Delete(); return true;
                case "pivots": return List(Pivots(ws), a, PivotGet);
                case "pivot": return Pivot((string)a[0], Yes(a, 1));

                // ---------- sheet ----------
                case "sheet.set": SheetSet(ws, (string)a[0], a[1]); return true;
                case "sheet.copy": return CopySheet(ws, (string)a[0]);
                case "sheets.from": return SheetsFrom((string)a[0], (object[])a[1]);
                case "outline": ws.Outline.ShowLevels(a[0] == null ? Skip : Int(a, 0), a[1] == null ? Skip : Int(a, 1)); return true;
                case "autofilter.off": ws.AutoFilterMode = false; return true;
                case "showall": if (ws.FilterMode) ws.ShowAllData(); return true;
                case "page.get": return PageGet(ws.PageSetup);
                case "page.set": PageSet(ws.PageSetup, (Dictionary<string, object>)a[0]); return true;
                case "notes": return Notes(ws);
                case "links": return ws.Hyperlinks.Cast<Excel.Hyperlink>().Where(h => h.Type == 0).Select(h => new Dictionary<string, object> { ["cell"] = Local(h.Range), ["address"] = h.Address, ["place"] = h.SubAddress }).ToArray();
                case "pivot.add": return AddPivot(Range(ws, a[0]), a[1], (string)a[2]);
                case "shapes": return List(Shapes(ws), a, ShapeGet);
                case "shape": return Shapes(ws).FirstOrDefault(s => Same(s.Name, (string)a[0])) ?? throw new StepError("ItemNotFound", "There is no shape named " + a[0]);
                case "shape.add": return AddShape(ws, (string)a[0], (string)a[1], (string)a[2]);
                case "slicer.add": return AddSlicer(ws, made[Int(a, 0)], (string)a[1], (string)a[2]);

                // ---------- range ----------
                case "entire.row": return r.EntireRow;
                case "remove":
                    try { r.Delete(Yes(a, 0) ? Excel.XlDeleteShiftDirection.xlShiftToLeft : Excel.XlDeleteShiftDirection.xlShiftUp); return true; }
                    catch (COMException e) when (!Bridge.IsBusy(e) && !r.Worksheet.ProtectContents) { throw new StepError("InsertDeleteConflict", e.Message); }
                case "group":
                    var lines = Yes(a, 1) ? r.EntireRow : r.EntireColumn;
                    if (Yes(a, 0)) lines.Group(Skip, Skip, Skip, Skip); else lines.Ungroup();
                    return true;
                case "clear.formats": r.ClearFormats(); return true;
                case "copy": Copy(r, Made<Excel.Range>(a, 0), (string)a[1], Yes(a, 2)); return true;
                case "cut": r.Cut(Made<Excel.Range>(a, 0)); return true;
                case "unmerge": if (!false.Equals((object)r.MergeCells)) r.UnMerge(); return true;  // Excel refuses it in a table, also when nothing is merged
                case "goal": return Goal(r, Num(a[0]), Made<Excel.Range>(a, 1));
                case "sort": Sort(r.Worksheet.Sort, r, (object[])a[0], Yes(a, 1)); return true;
                case "range.filter": if (a[1] == null) r.AutoFilter(Int(a, 0) + 1, Skip, Excel.XlAutoFilterOperator.xlAnd, Skip, Skip); else Filter(r, Int(a, 0) + 1, (Dictionary<string, object>)a[1]); return true;
                case "shown": return Num((object)((Excel.Range)(object)Part(r, 0, 0, r.Rows.Count, 1).SpecialCells(Excel.XlCellType.xlCellTypeVisible, Skip)).CountLarge);
                case "duplicates": r.RemoveDuplicates(((object[])a[0]).Select(i => (object)((int)Num(i) + 1)).ToArray(), Yes(a, 1) ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo); return true;
                case "note.set":
                    r.ClearComments();
                    if (a[0] != null) r.AddComment(a[0]).Shape.TextFrame.AutoSize = true;
                    return true;
                case "link.set":
                    var link = (Dictionary<string, object>)a[0];
                    r.Worksheet.Hyperlinks.Add(r, Text(link, "address") ?? "", Text(link, "place") ?? Skip, Text(link, "tip") ?? Skip, Text(link, "text") ?? Skip);
                    return true;
                case "link.clear": r.Hyperlinks.Delete(); return true;
                case "rules": return At(r, () => Rules(r).Select(Rule).ToArray());
                case "rule.add": return At(r, () => { AddRule(r, (Dictionary<string, object>)a[0]); return true; });
                case "rule.delete": Call(Rules(r).ElementAt(Int(a, 0)), "Delete"); return true;
                case "rules.clear": r.FormatConditions.Delete(); return true;
                case "validation.get": return At(r, () => ValidationGet(r));
                case "validation.set": return At(r, () => { ValidationSet(r, (Dictionary<string, object>)a[0]); return true; });

                // ---------- table ----------
                case "table.unlist": t.Unlist(); return true;
                case "table.sort": Sort(t.Sort, t.Range, (object[])a[0], true); return true;
                case "total.set": Column(t, a[0]).TotalsCalculation = (Excel.XlTotalsCalculation)Array.IndexOf(new[] { "None", "Sum", "Average", "Count", "CountNumbers", "Min", "Max" }, (string)a[1]); return true;

                // ---------- pivot table ----------
                case "pivot.get": return a.Select(n => PivotGet(p, (string)n)).ToArray();
                case "pivot.set": PivotSet(p, (string)a[0], a[1]); return true;
                case "pivot.fields": Fields(p, (string)a[0], ((object[])a[1]).Select(f => (Dictionary<string, object>)f).ToList()); return true;
                case "pivot.group": return Group(p, (string)a[0], (object[])a[1]);
                case "pivot.calculated": Calculated(p, (string)a[0], (string)a[1]); return true;
                case "pivot.sort": SortItems(p, Field(p, (string)a[0]), (string)a[1], (string)a[2]); return true;
                case "pivot.refresh": p.RefreshTable(); return true;
                case "pivot.delete": p.TableRange2.Clear(); return true;

                // ---------- shape ----------
                case "shape.get": return a.Select(n => ShapeGet(x, (string)n)).ToArray();
                case "shape.set": ShapeSet(x, (string)a[0], a[1]); return true;
                case "shape.delete": x.Delete(); return true;
            }
            return ForFormulas(step, ws, r, a) ?? Slides(step, a) ?? throw new StepError("InvalidArgument", "Unknown step: " + step + ". The add-in and its page are not the same version: close Excel and open it again.");
        }

        /// <summary>
        /// What must one cell be, so that a formula gives this result? Goal Seek of Excel changes the cell to find out; it gets its own number back.
        /// Goal Seek stops at a difference of 0.001, which is a lot for a percentage, so it looks closer than that here.
        /// </summary>
        object Goal(Excel.Range formula, double target, Excel.Range input)
        {
            object was = input.Value2;
            double change = app.MaxChange; int most = app.MaxIterations; var mode = app.Calculation;
            try
            {
                app.MaxChange = Math.Max(Math.Abs(target), 1) * 1e-10; app.MaxIterations = 1000;
                if (mode != Excel.XlCalculation.xlCalculationAutomatic) app.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
                formula.GoalSeek(target, input);
                return new[] { input.Value2 as double?, formula.Value2 as double? }.Cast<object>().ToArray();  // an error such as #DIV/0! is not a double
            }
            finally
            {
                input.Value2 = was;
                app.MaxChange = change; app.MaxIterations = most; app.Calculation = mode;
            }
        }

        // ---------- small helpers ----------
        static bool Same(string a, string b) => string.Equals(a, b, StringComparison.CurrentCultureIgnoreCase);
        static string Text(Dictionary<string, object> o, string key) => o.TryGetValue(key, out object v) && v != null ? Say(v) : null;
        static object Get(object o, string name) => LateCall(o, name, BindingFlags.GetProperty);
        static void Set(object o, string name, object v) => LateCall(o, name, BindingFlags.SetProperty, v);
        static object Call(object o, string name, params object[] args) => LateCall(o, name, BindingFlags.InvokeMethod, args);
        static string Local(Excel.Range r) => string.Join(",", r.Areas.Cast<Excel.Range>().Select(x => x.Address[false, false, Excel.XlReferenceStyle.xlA1, Skip, Skip]));

        /// <summary>The name that belongs to a number of Excel, and the other way round.</summary>
        sealed class Words : Dictionary<string, int>
        {
            public string Of(object n) { int i = (int)Num(n); return this.FirstOrDefault(k => k.Value == i).Key ?? "other"; }
            public int this[string name, string what] => name != null && TryGetValue(name, out int n) ? n : throw new StepError("InvalidArgument", "Unknown " + what + ": " + name);
        }

        /// <summary>Do this on a sheet without the user seeing another sheet afterwards.</summary>
        void Behind(Action work)
        {
            object open = book.ActiveSheet;
            Quietly(() => { try { work(); } finally { Show(open); } });
        }

        // ---------- sheets ----------
        void SheetSet(Excel.Worksheet s, string p, object v)
        {
            switch (p)
            {
                case "name": s.Name = (string)v; return;
                case "visibility": s.Visible = "Visible".Equals(v) ? Excel.XlSheetVisibility.xlSheetVisible : "VeryHidden".Equals(v) ? Excel.XlSheetVisibility.xlSheetVeryHidden : Excel.XlSheetVisibility.xlSheetHidden; return;
                case "tabColor": if (v == null || "none".Equals(v)) s.Tab.ColorIndex = Excel.XlColorIndex.xlColorIndexNone; else s.Tab.Color = Colour(v); return;
                case "gridlines": View(s).DisplayGridlines = (bool)v; return;
                case "position":
                    int to = Math.Max(1, Math.Min((int)Num(v), book.Sheets.Count));
                    if (to != s.Index) Behind(() => { object there = book.Sheets[to]; if (to < s.Index) s.Move(there, Skip); else s.Move(Skip, there); });
                    return;
            }
            throw new StepError("InvalidArgument", "Unknown: sheet " + p);
        }

        Excel.WorksheetView View(Excel.Worksheet s) => (Excel.WorksheetView)(object)window.SheetViews[s.Index];

        object CopySheet(Excel.Worksheet s, string name)
        {
            Excel.Worksheet copy = null;
            Behind(() =>
            {
                s.Copy(Skip, s);
                copy = (Excel.Worksheet)(object)book.Sheets[s.Index + 1];
                try { if (name != null) copy.Name = name; } catch { copy.Delete(); throw; }
            });
            return copy;
        }

        // ---------- whole sheets of another workbook ----------
        /// <summary>
        /// Brings sheets of another workbook to the end of this one with Excel's own copy, so formulas, formats, tables and charts come along. from: the name
        /// of an open workbook, or the path of a file, which is opened to read only, without its macros, and closed again. Without sheets: what sheets there are.
        /// They go by a new workbook. Copied straight into this one, a formula with a table or a name that exists here too takes the one of here: a wrong
        /// number, and Excel does not say so. In the new workbook those get another name first.
        /// </summary>
        object SheetsFrom(string from, object[] sheets)
        {
            object result = null, open = book.ActiveSheet;
            Excel.Workbook source = null, between = null;
            bool opened = false;
            var macros = app.AutomationSecurity;
            Quietly(() =>
            {
                try
                {
                    app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    source = app.Workbooks.Cast<Excel.Workbook>().FirstOrDefault(b => Same(b.Name, from) || Same(b.FullName, from));
                    if (source == null) { source = OpenToRead(from); opened = true; }
                    if (source.Name == book.Name) throw new StepError("InvalidArgument", "That is this workbook itself");
                    var there = source.Worksheets.Cast<Excel.Worksheet>().ToList();
                    if (sheets == null)
                    {
                        result = new Dictionary<string, object> { ["sheets"] = there.Select(s => new Dictionary<string, object> { ["name"] = s.Name, ["visibility"] = SheetGet(s, "visibility"), ["used"] = Local(s.UsedRange) }).ToArray() };
                        return;
                    }
                    var chosen = sheets.Select(n => there.FirstOrDefault(s => Same(s.Name, (string)n)) ?? throw new StepError("NoSheet", source.Name + " has no sheet named “" + n + "”. It has: " + string.Join(", ", there.Select(s => s.Name)))).ToList();
                    var deep = chosen.FirstOrDefault(s => s.Visible == Excel.XlSheetVisibility.xlSheetVeryHidden);
                    if (deep != null) throw new StepError("InvalidArgument", "“" + deep.Name + "” is hidden in a way that Excel does not copy. Only who made " + source.Name + " can show it");
                    if (source.Date1904 != book.Date1904) throw new StepError("InvalidArgument", source.Name + " counts its dates from another year (1904) than this workbook or the other way round, so every date would move by 4 years. Copy the cells as values instead");
                    string[] names = there.Where(chosen.Contains).Select(s => s.Name).ToArray();  // Excel keeps them in the order of the workbook

                    var had = chosen.Select(Special).ToList();
                    between = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                    var empty = (Excel.Worksheet)(object)between.Worksheets[1];  // stays behind: a workbook always has a sheet that can be seen
                    empty.Name = "Claude x Databricks";
                    ((Excel.Sheets)(object)source.Sheets[names]).Copy(Skip, empty);
                    var copies = between.Worksheets.Cast<Excel.Worksheet>().Skip(1).ToList();
                    var has = copies.Select(Special).ToList();
                    var renamed = OtherNames(between, copies);
                    var came = Names(between).Select(n => n.Name).Where(n => !n.StartsWith("_xl")).ToArray();
                    var still = StillTo(source, between, copies);
                    bool code = between.HasVBProject;

                    int last = book.Sheets.Count;
                    ((Excel.Sheets)(object)between.Sheets[copies.Select(s => s.Name).ToArray()]).Move(Skip, book.Sheets[last]);
                    result = new Dictionary<string, object>
                    {
                        ["sheets"] = names.Select((n, i) => new Dictionary<string, object> { ["from"] = n, ["name"] = ((Excel.Worksheet)(object)book.Sheets[last + 1 + i]).Name }).ToArray(),
                        ["file"] = source.Name, ["names"] = came, ["renamed"] = renamed, ["still"] = still, ["macros"] = code,
                        ["rules"] = had.Sum(x => x[0]) - has.Sum(x => x[0]), ["checks"] = had.Sum(x => x[1]) - has.Sum(x => x[1]),
                    };
                }
                finally
                {
                    between?.Close(false, Skip, Skip);
                    if (opened) source.Close(false, Skip, Skip);
                    app.AutomationSecurity = macros;
                    Show(open);  // also because Excel leaves the new sheets selected together: what the user types then goes into all of them
                }
            });
            return result;
        }

        Excel.Workbook OpenToRead(string path)
        {
            if (!Path.IsPathRooted(path)) throw new StepError("NoFile", "No open workbook has the name “" + path + "”");
            if (app.Workbooks.Cast<Excel.Workbook>().Any(b => Same(b.Name, Path.GetFileName(path)))) throw new StepError("InvalidArgument", "A workbook named “" + Path.GetFileName(path) + "” is open already, and Excel cannot open a second one with that name. Is it the same file? Then give its name only, without the folder");
            // the password is a guess that is always wrong: without one, Excel would ask the user for it in a window
            try { return app.Workbooks.Open(path, 0, true, Skip, "-", Skip, true, Skip, Skip, false, false, Skip, false, Skip, Skip); }
            catch (COMException e) when (!Bridge.IsBusy(e)) { throw new StepError("NoFile", e.Message.Contains("password") ? "“" + Path.GetFileName(path) + "” has a password. The user has to open it in Excel first" : e.Message); }
        }

        /// <summary>How many colour rules a sheet has, and how many cells with a dropdown or another check. Excel leaves out those that read a sheet that does not come along.</summary>
        static double[] Special(Excel.Worksheet s)
        {
            double cells = 0;
            try { cells = Num((object)((Excel.Range)(object)s.Cells.SpecialCells(Excel.XlCellType.xlCellTypeAllValidation, Skip)).CountLarge); }
            catch (COMException e) when (!Bridge.IsBusy(e)) { }  // there are none
            return new[] { s.Cells.FormatConditions.Count, cells };
        }

        /// <summary>Gives names and tables that exist in this workbook too another name, and their formulas follow. [[the old one, the new one]]</summary>
        object[] OtherNames(Excel.Workbook between, List<Excel.Worksheet> copies)
        {
            var names = Names(between).Where(n => !n.Name.StartsWith("_xl")).ToList();
            var tables = copies.SelectMany(s => s.ListObjects.Cast<Excel.ListObject>()).ToList();
            var here = new HashSet<string>(Names(book).Select(n => n.Name).Concat(book.Worksheets.Cast<Excel.Worksheet>().SelectMany(s => s.ListObjects.Cast<Excel.ListObject>()).Select(t => t.Name)), StringComparer.OrdinalIgnoreCase);
            var taken = new HashSet<string>(here.Concat(names.Select(n => n.Name)).Concat(tables.Select(t => t.Name)), StringComparer.OrdinalIgnoreCase);
            var all = new List<object>();
            void Other(string was, Action<string> set)
            {
                if (!here.Contains(was)) return;
                int i = 2;
                while (!taken.Add(was + "_" + i)) i++;
                set(was + "_" + i);
                all.Add(new object[] { was, was + "_" + i });
            }
            foreach (var n in names) Other(n.Name, x => n.Name = x);
            foreach (var t in tables) Other(t.Name, x => t.Name = x);
            return all.ToArray();
        }

        /// <summary>What still reads the workbook that the sheets come from: how many formulas, which of its sheets, and the pivot tables. null: nothing.</summary>
        static object StillTo(Excel.Workbook source, Excel.Workbook between, List<Excel.Worksheet> copies)
        {
            var pivots = copies.SelectMany(s => ((Excel.PivotTables)s.PivotTables(Skip)).Cast<Excel.PivotTable>()).Where(p => { try { return p.SourceData is string d && d.Contains(source.Name); } catch (COMException e) when (!Bridge.IsBusy(e)) { return false; } }).Select(p => p.Name).ToArray();
            bool linked = (object)between.LinkSources(Excel.XlLink.xlExcelLinks) is Array all && all.Cast<object>().Any(x => Same(x as string, source.FullName));
            if (!linked && pivots.Length == 0) return null;
            string name = Regex.Escape(source.Name.Replace("'", "''"));
            Regex sheet = new Regex(@"\[" + name + @"\]((?:[^'!]|'')+)'?!", RegexOptions.IgnoreCase), other = new Regex(name + @"'?!([\w.\\]+)", RegexOptions.IgnoreCase);
            var tables = source.Worksheets.Cast<Excel.Worksheet>().SelectMany(s => s.ListObjects.Cast<Excel.ListObject>().Select(t => new { t.Name, Sheet = s.Name })).ToList();
            var sheets = new HashSet<string>();
            bool Look(string f)
            {
                if (f == null || f.IndexOf(source.Name.Replace("'", "''"), StringComparison.OrdinalIgnoreCase) < 0) return false;
                foreach (Match m in sheet.Matches(f)) sheets.Add(m.Groups[1].Value.Replace("''", "'"));
                foreach (Match m in other.Matches(f)) { var t = tables.FirstOrDefault(x => Same(x.Name, m.Groups[1].Value)); if (t != null) sheets.Add(t.Sheet); }
                return true;
            }
            double formulas = 0;
            if (linked)
            {
                foreach (var s in copies) if (Scan(s, (v, f) => Look(f), 0) is Dictionary<string, object> found) formulas += (double)found["count"];
                foreach (var n in Names(between)) Look((string)(object)n.RefersTo);
            }
            return new Dictionary<string, object> { ["formulas"] = formulas, ["sheets"] = sheets.ToArray(), ["pivots"] = pivots };
        }

        // ---------- printing ----------
        static readonly Words Paper = new Words { ["Letter"] = 1, ["Legal"] = 5, ["A3"] = 8, ["A4"] = 9, ["A5"] = 11 };
        static readonly string[] Corners = { "LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter" };

        static object Fit(object pages) => pages is bool ? null : pages;  // false: as many pages as it takes

        static Dictionary<string, object> PageGet(Excel.PageSetup s)
        {
            var o = new Dictionary<string, object>
            {
                ["orientation"] = s.Orientation == Excel.XlPageOrientation.xlLandscape ? "Landscape" : "Portrait", ["paper"] = Paper.Of((int)s.PaperSize), ["print_area"] = s.PrintArea,
                ["title_rows"] = s.PrintTitleRows, ["title_columns"] = s.PrintTitleColumns, ["center"] = s.CenterHorizontally,
            };
            object zoom = s.Zoom;
            if (zoom is bool) { o["fit_wide"] = Fit((object)s.FitToPagesWide); o["fit_tall"] = Fit((object)s.FitToPagesTall); } else o["scale"] = zoom;
            foreach (string c in Corners) o[c] = Get(s, c);
            return o;
        }

        static void PageSet(Excel.PageSetup s, Dictionary<string, object> o)
        {
            foreach (var k in o)
                switch (k.Key)
                {
                    case "orientation": s.Orientation = "Landscape".Equals(k.Value) ? Excel.XlPageOrientation.xlLandscape : Excel.XlPageOrientation.xlPortrait; break;
                    case "paper": if (!"other".Equals(k.Value)) s.PaperSize = (Excel.XlPaperSize)Paper[(string)k.Value, "paper size"]; break;
                    case "print_area": s.PrintArea = (string)k.Value ?? ""; break;
                    case "title_rows": s.PrintTitleRows = (string)k.Value ?? ""; break;
                    case "title_columns": s.PrintTitleColumns = (string)k.Value ?? ""; break;
                    case "center": s.CenterHorizontally = (bool)k.Value; break;
                    case "scale": s.Zoom = (int)Num(k.Value); break;
                    case "fit_wide": s.Zoom = false; s.FitToPagesWide = k.Value == null || Num(k.Value) < 1 ? false : (object)(int)Num(k.Value); break;
                    case "fit_tall": s.Zoom = false; s.FitToPagesTall = k.Value == null || Num(k.Value) < 1 ? false : (object)(int)Num(k.Value); break;
                    default: if (Corners.Contains(k.Key)) { Set(s, k.Key, (string)k.Value ?? ""); break; } throw new StepError("InvalidArgument", "Unknown: page " + k.Key);
                }
        }

        // ---------- copying, sorting ----------
        static readonly Words Parts = new Words { ["All"] = -4104, ["Values"] = -4163, ["Formulas"] = -4123, ["Formats"] = -4122, ["ColumnWidths"] = 8, ["ValuesAndNumberFormats"] = 12 };

        void Copy(Excel.Range from, Excel.Range to, string what, bool transpose)
        {
            if (what == "All" && !transpose) { from.Copy(to); return; }
            Picture.KeepClipboard(() =>  // Excel does the rest only through the clipboard
            {
                from.Copy(Skip);
                try { to.PasteSpecial((Excel.XlPasteType)Parts[what, "part to copy"], Excel.XlPasteSpecialOperation.xlPasteSpecialOperationNone, Skip, transpose); }
                finally { app.CutCopyMode = 0; }
                return true;
            });
        }

        /// <summary>keys: [[column from 0, descending], …]</summary>
        static void Sort(Excel.Sort sort, Excel.Range r, object[] keys, bool header)
        {
            bool table = r.ListObject != null;
            sort.SortFields.Clear();
            foreach (object[] k in keys)
                sort.SortFields.Add(Part(r, 0, Int(k, 0), r.Rows.Count, 1), Excel.XlSortOn.xlSortOnValues, Yes(k, 1) ? Excel.XlSortOrder.xlDescending : Excel.XlSortOrder.xlAscending, Skip, Excel.XlSortDataOption.xlSortNormal);
            if (!table) sort.SetRange(r);  // a table knows its own rows
            sort.Header = header ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo;
            sort.MatchCase = false;
            sort.Orientation = (Excel.XlSortOrientation)1;  // rows, from top to bottom
            sort.Apply();
            if (!table) sort.SortFields.Clear();
        }

        // ---------- names ----------
        Excel.Name Named(string name) => Names(book).FirstOrDefault(n => Same(n.Name, name)) ?? throw new StepError("ItemNotFound", "There is no name " + name);

        // ---------- notes and comments ----------
        /// <summary>Notes, and the newer comments with answers. Excel also lists each of those as a note with a standard text.</summary>
        static object Notes(Excel.Worksheet s)
        {
            var all = new List<object>();
            var threads = new HashSet<string>();
            if (!(Late(s, "CommentsThreaded") is bool))
            {
                object list = Get(s, "CommentsThreaded");
                for (int i = 1, n = (int)Num(Get(list, "Count")); i <= n; i++)
                {
                    object c = LateCall(list, "Item", BindingFlags.GetProperty | BindingFlags.InvokeMethod, i), replies = Get(c, "Replies");
                    string cell = Local((Excel.Range)Get(c, "Parent"));
                    threads.Add(cell);
                    var texts = new List<object>();
                    for (int j = 1, m = (int)Num(Get(replies, "Count")); j <= m; j++) { object y = LateCall(replies, "Item", BindingFlags.GetProperty | BindingFlags.InvokeMethod, j); texts.Add(Get(Get(y, "Author"), "Name") + ": " + Said(y)); }
                    all.Add(new Dictionary<string, object> { ["cell"] = cell, ["comment"] = Said(c), ["author"] = Get(Get(c, "Author"), "Name"), ["answers"] = texts });
                }
            }
            foreach (Excel.Comment c in s.Comments)
            {
                string cell = Local((Excel.Range)(object)c.Parent);
                if (!threads.Contains(cell)) all.Add(new Dictionary<string, object> { ["cell"] = cell, ["note"] = c.Text(Skip, Skip, Skip), ["author"] = c.Author });
            }
            return all;
        }
        static string Said(object comment) => (string)LateCall(comment, "Text", BindingFlags.GetProperty | BindingFlags.InvokeMethod);

        // ---------- formulas in rules ----------
        /// <summary>
        /// A formula in a rule is written for the first cell of its range. Excel reads it like that too, but older versions
        /// read it from the selected cell. So the first cell is selected meanwhile, when that is possible.
        /// </summary>
        T At<T>(Excel.Range r, Func<T> work)
        {
            var s = r.Worksheet;
            if (app.ActiveWindow?.Hwnd != window.Hwnd || s.Visible != Excel.XlSheetVisibility.xlSheetVisible || s.ProtectContents) return work();
            object open = window.ActiveSheet;
            bool screen = app.ScreenUpdating;
            T result = default(T);
            app.ScreenUpdating = false;
            try
            {
                Quietly(() =>
                {
                    s.Activate();
                    object selected = window.Selection;
                    var cell = window.ActiveCell;
                    int row = window.ScrollRow, column = window.ScrollColumn;
                    First(r).Select();
                    try { result = work(); }
                    finally
                    {
                        LateCall(selected, "Select", BindingFlags.InvokeMethod);  // cells, or a shape
                        if (selected is Excel.Range) cell.Activate();
                        window.ScrollRow = row; window.ScrollColumn = column;
                        Show(open);
                    }
                });
            }
            finally { app.ScreenUpdating = screen; }
            return result;
        }

        string ForRule(object v) => v is double d ? Separators(Json.Number(d)) : v is string f && f.StartsWith("=", StringComparison.Ordinal) ? Separators(f) : Say(v);

        static Excel.Range First(Excel.Range r) => Part(r, 0, 0, 1, 1);

        /// <summary>"=IF(A1>0.5,1,2)" is "=IF(A1>0,5;1;2)" where Windows writes a comma in numbers.</summary>
        string Separators(string f)
        {
            Own(out string point, out string list);
            return point == "." && list == "," ? f : Regex.Replace(f, Quoted + "|(?<=\\d)\\.(?=\\d)|,", m => m.Value == "." ? point : m.Value == "," ? list : m.Value);
        }

        /// <summary>The other way round: what Excel gives, as a number, or as a formula with the separators that Claude knows.</summary>
        object English(object v)
        {
            Own(out string point, out string list);
            if (!(v is string f)) return v;
            if (double.TryParse(f.TrimStart('=').Replace(point, "."), NumberStyles.Float, CultureInfo.InvariantCulture, out double d)) return d;
            if (point == "." && list == "," || !f.StartsWith("=", StringComparison.Ordinal)) return f;
            return Regex.Replace(f, Quoted + "|(?<=\\d)" + Regex.Escape(point) + "(?=\\d)|" + Regex.Escape(list), m => m.Value == point ? "." : m.Value == list ? "," : m.Value);
        }

        const string Quoted = "\"[^\"]*\"|'[^']*'|\\{[^}]*\\}";

        void Own(out string point, out string list) => Own(app, out point, out list);

        static void Own(Excel.Application app, out string point, out string list)
        {
            point = (object)app.International[Excel.XlApplicationInternational.xlDecimalSeparator] as string ?? ".";
            list = (object)app.International[Excel.XlApplicationInternational.xlListSeparator] as string ?? ",";
            if (list == point) list = ";";
        }

        static readonly Words Operators = new Words { ["between"] = 1, ["not_between"] = 2, ["="] = 3, ["<>"] = 4, [">"] = 5, ["<"] = 6, [">="] = 7, ["<="] = 8 };

        // ---------- conditional formatting ----------
        static readonly Words RuleKinds = new Words { ["cell"] = 1, ["formula"] = 2, ["color_scale"] = 3, ["data_bar"] = 4, ["top"] = 5, ["icons"] = 6, ["duplicate"] = 8, ["text"] = 9, ["blank"] = 10, ["date"] = 11, ["average"] = 12, ["not_blank"] = 13, ["error"] = 16, ["no_error"] = 17 };
        static readonly Words IconSets = new Words { ["arrows"] = 1, ["flags"] = 3, ["traffic_lights"] = 4, ["signs"] = 6, ["symbols"] = 7, ["ratings"] = 13 };

        static List<object> Rules(Excel.Range r)
        {
            var list = r.FormatConditions;
            var all = new List<object>();
            for (int i = 1; i <= list.Count; i++) all.Add((object)list.Item(i));
            return all;
        }

        object Rule(object f)
        {
            string kind = RuleKinds.Of(Get(f, "Type"));
            var o = new Dictionary<string, object> { ["kind"] = kind, ["cells"] = Local((Excel.Range)Get(f, "AppliesTo")) };
            switch (kind)
            {
                case "cell":
                    o["operator"] = Operators.Of(Get(f, "Operator")); o["value"] = English(Get(f, "Formula1"));
                    if ((string)o["operator"] == "between" || (string)o["operator"] == "not_between") o["value2"] = English(Get(f, "Formula2"));
                    break;
                case "formula": o["formula"] = English(Get(f, "Formula1")); break;
                case "text": o["text"] = Get(f, "Text"); break;
                case "top": if (Num(Get(f, "TopBottom")) == 0) o["kind"] = "bottom"; o["rank"] = Get(f, "Rank"); o["percent"] = Get(f, "Percent"); break;
                case "duplicate": o["kind"] = "duplicate or unique"; break;  // which of the two is in DupeUnique, but Excel crashes when that is read on a sheet that is not in front
                case "average": o["kind"] = Num(Get(f, "AboveBelow")) == 0 ? "above_average" : "below_average"; break;
            }
            if (kind != "color_scale" && kind != "data_bar" && kind != "icons")
            {
                object fill = Mixed(Get(Get(f, "Interior"), "ColorIndex")) || Num(Get(Get(f, "Interior"), "ColorIndex")) == None ? null : Get(Get(f, "Interior"), "Color"), color = Get(Get(f, "Font"), "Color"), bold = Get(Get(f, "Font"), "Bold");
                if (!Mixed(fill)) o["fill"] = fill;
                if (!Mixed(color)) o["color"] = color;
                if (!Mixed(bold)) o["bold"] = bold;
            }
            return o;
        }

        void AddRule(Excel.Range r, Dictionary<string, object> o)
        {
            var list = r.FormatConditions;
            string kind = Text(o, "kind");
            object Plainly(int type, object how = null, object one = null, object two = null) => list.Add((Excel.XlFormatConditionType)type, how ?? Skip, one ?? Skip, two ?? Skip, Skip, Skip, Skip, Skip);
            object f;
            try
            {
                switch (kind)
                {
                    case "cell": f = Plainly(1, Operators[Text(o, "operator"), "operator"], ForRule(o["value"]), o.TryGetValue("value2", out object second) && second != null ? ForRule(second) : null); break;
                    case "formula": f = Plainly(2, null, ForRule(o["formula"])); break;
                    case "text": f = list.Add((Excel.XlFormatConditionType)9, Skip, Skip, Skip, Text(o, "text"), Excel.XlContainsOperator.xlContains, Skip, Skip); break;
                    case "blank": case "not_blank": case "error": f = Plainly(RuleKinds[kind]); break;
                    case "duplicate": case "unique": f = list.AddUniqueValues(); Set(f, "DupeUnique", kind == "unique" ? 0 : 1); break;
                    case "above_average": case "below_average": f = list.AddAboveAverage(); Set(f, "AboveBelow", kind == "above_average" ? 0 : 1); break;
                    case "top": case "bottom":
                        f = list.AddTop10();
                        Set(f, "TopBottom", kind == "top" ? 1 : 0);
                        Set(f, "Percent", true.Equals(o.TryGetValue("percent", out object percent) ? percent : null));
                        Set(f, "Rank", o.TryGetValue("rank", out object rank) && rank != null ? (int)Num(rank) : 10);
                        break;
                    case "color_scale":
                        var colors = (object[])o["colors"];
                        var scale = (Excel.ColorScale)(object)list.AddColorScale(colors.Length);
                        for (int i = 0; i < colors.Length; i++) scale.ColorScaleCriteria[i + 1].FormatColor.Color = Colour(colors[i]);
                        return;
                    case "data_bar":
                        var bar = (Excel.Databar)(object)list.AddDatabar();
                        if (Text(o, "color") != null) ((Excel.FormatColor)(object)bar.BarColor).Color = Colour(o["color"]);
                        return;
                    case "icons":
                        var icons = (Excel.IconSetCondition)(object)list.AddIconSetCondition();
                        icons.IconSet = book.IconSets[IconSets[Text(o, "icons") ?? "arrows", "set of icons"]];
                        return;
                    default: throw new StepError("InvalidArgument", "Unknown kind of rule: " + kind);
                }
            }
            catch (Exception e) when ((e is COMException || e is ArgumentException) && !Bridge.IsBusy(e) && !r.Worksheet.ProtectContents && (kind == "cell" || kind == "formula")) { throw new StepError("InvalidFormula", "Excel does not accept this rule. Check its formula or values"); }
            if (Text(o, "fill") != null) Set(Get(f, "Interior"), "Color", Colour(o["fill"]));
            if (Text(o, "color") != null) Set(Get(f, "Font"), "Color", Colour(o["color"]));
            if (o.TryGetValue("bold", out object bold) && bold is bool) Set(Get(f, "Font"), "Bold", bold);
            Set(f, "StopIfTrue", false);
        }

        // ---------- what may be typed in a cell ----------
        static readonly Words Allowed = new Words { ["whole"] = 1, ["decimal"] = 2, ["list"] = 3, ["date"] = 4, ["time"] = 5, ["length"] = 6, ["formula"] = 7 };
        static readonly Words Alerts = new Words { ["stop"] = 1, ["warning"] = 2, ["information"] = 3 };

        object ValidationGet(Excel.Range r)
        {
            var v = r.Validation;
            try
            {
                string kind = Allowed.Of((int)v.Type);
                if (kind == "other") return null;
                Own(out _, out string list);
                var o = new Dictionary<string, object> { ["kind"] = kind, ["value"] = kind == "list" && !v.Formula1.StartsWith("=", StringComparison.Ordinal) ? (object)v.Formula1.Split(list[0]) : English(v.Formula1), ["alert"] = Alerts.Of(v.AlertStyle), ["ignore_blank"] = v.IgnoreBlank, ["show_error"] = v.ShowError };
                if (kind != "list" && kind != "formula") { o["operator"] = Operators.Of(v.Operator); if (v.Operator <= 2) o["value2"] = English(v.Formula2); }
                if (!string.IsNullOrEmpty(v.InputMessage)) { o["input_title"] = v.InputTitle; o["input_message"] = v.InputMessage; }
                if (!string.IsNullOrEmpty(v.ErrorMessage)) { o["error_title"] = v.ErrorTitle; o["error_message"] = v.ErrorMessage; }
                return o;
            }
            catch (COMException e) when (!Bridge.IsBusy(e)) { return null; }  // nothing is set, or not the same everywhere
        }

        void ValidationSet(Excel.Range r, Dictionary<string, object> o)
        {
            var v = r.Validation;
            v.Delete();
            if (o == null) return;
            string kind = Text(o, "kind");
            Own(out _, out string list);
            object one = o["value"] is object[] items ? string.Join(list, items.Select(Say)) : ForRule(o["value"]);
            object two = o.TryGetValue("value2", out object second) && second != null ? ForRule(second) : Skip;
            try { v.Add((Excel.XlDVType)Allowed[kind, "kind of check"], (Excel.XlDVAlertStyle)Alerts[Text(o, "alert") ?? "stop", "alert"], Operators[Text(o, "operator") ?? "between", "operator"], one, two); }
            catch (COMException e) when (!Bridge.IsBusy(e) && !r.Worksheet.ProtectContents) { throw new StepError("InvalidFormula", "Excel does not accept this check. Look at its values: a list of texts may have 255 characters in all, a longer one must be in cells"); }
            v.IgnoreBlank = !(o.TryGetValue("ignore_blank", out object blank) && false.Equals(blank));
            if (kind == "list") v.InCellDropdown = true;
            if (Text(o, "input_message") != null) { v.InputTitle = Text(o, "input_title") ?? ""; v.InputMessage = Text(o, "input_message"); }
            if (Text(o, "error_message") != null) { v.ErrorTitle = Text(o, "error_title") ?? ""; v.ErrorMessage = Text(o, "error_message"); }
            if (o.TryGetValue("show_error", out object show) && show is bool on) v.ShowError = on;
        }

        // ---------- pivot tables ----------
        static readonly Words Sums = new Words { ["Sum"] = -4157, ["Count"] = -4112, ["Average"] = -4106, ["Max"] = -4136, ["Min"] = -4139, ["Product"] = -4149, ["CountNumbers"] = -4113, ["StdDev"] = -4155, ["Var"] = -4164 };
        static readonly Words Places = new Words { ["rows"] = 1, ["columns"] = 2, ["filters"] = 3 };

        IEnumerable<Excel.PivotTable> Pivots(Excel.Worksheet on) => (on != null ? new[] { on } : book.Worksheets.Cast<Excel.Worksheet>()).SelectMany(s => ((Excel.PivotTables)(object)s.PivotTables(Skip)).Cast<Excel.PivotTable>());

        Excel.PivotTable Pivot(string name, bool orNull) => Pivots(null).FirstOrDefault(p => Same(p.Name, name)) ?? (orNull ? null : throw new StepError("ItemNotFound", "There is no pivot table named " + name));

        Excel.PivotCache Cache(object source)
        {
            string data = source is string table ? table : null;
            if (data == null)
            {
                made.TryGetValue((int)Num(source), out object o);
                var r = o as Excel.Range ?? throw new StepError("ItemNotFound", "There is no data for the pivot table");
                data = "'" + r.Worksheet.Name.Replace("'", "''") + "'!" + r.Address[true, true, Excel.XlReferenceStyle.xlR1C1, Skip, Skip];
            }
            return book.PivotCaches().Create(Excel.XlPivotTableSourceType.xlDatabase, data, 6);  // 6: Excel 2016 and later
        }

        object AddPivot(Excel.Range to, object source, string name)
        {
            try { return Cache(source).CreatePivotTable(to, name, Skip, 6); }
            catch (COMException e) when (!Bridge.IsBusy(e) && !to.Worksheet.ProtectContents) { throw new StepError("InvalidArgument", "Excel cannot make this pivot table. Every column of the data needs a header, and the place for it must be free of other pivot tables"); }
        }

        static IEnumerable<Excel.PivotField> In(Excel.PivotTable p, string place)
        {
            object fields = (object)(place == "rows" ? p.RowFields[Skip] : place == "columns" ? p.ColumnFields[Skip] : place == "filters" ? p.PageFields[Skip] : place == "values" ? p.DataFields[Skip] : p.PivotFields(Skip));
            var all = fields is Excel.PivotFields list ? list.Cast<Excel.PivotField>() : fields is Excel.PivotField one ? new[] { one } : new Excel.PivotField[0];
            string values = place == "values" ? null : ValuesName(p);
            return all.Where(f => values == null || f.Name != values).OrderBy(f => place == "all" ? 0 : Num((object)f.Position)).ToList();
        }

        /// <summary>With several values Excel adds a field of its own, "Values". That is not a column of the data.</summary>
        static string ValuesName(Excel.PivotTable p)
        {
            try { return p.DataPivotField.Name; } catch (COMException e) when (!Bridge.IsBusy(e)) { return "Values"; }
        }

        object PivotGet(Excel.PivotTable p, string what)
        {
            switch (what)
            {
                case "name": return p.Name;
                case "cells": return Address(p.TableRange2);
                case "source": try { return (object)p.SourceData as string; } catch (COMException e) when (!Bridge.IsBusy(e)) { return null; }  // e.g. from the data model
                case "fields": return In(p, "all").Select(f => f.Name).ToArray();
                case "rows": case "columns": return In(p, what).Select(f => f.Name).ToArray();
                case "filters": return In(p, what).Select(f => new Dictionary<string, object> { ["field"] = f.Name, ["items"] = Shown(f) }).ToArray();
                case "values": return In(p, what).Select(f => new Dictionary<string, object> { ["field"] = f.SourceName, ["function"] = Sums.Of((int)f.Function), ["name"] = f.Name, ["format"] = f.NumberFormat, ["show_as"] = ShownAs(f, out object of, out object item), ["base_field"] = of, ["base_item"] = item }).ToArray();
                case "calculated": return ((System.Collections.IEnumerable)(object)p.CalculatedFields()).Cast<Excel.PivotField>().Select(f => new Dictionary<string, object> { ["name"] = f.Name, ["formula"] = f.StandardFormula }).ToArray();
                case "groups": return In(p, "all").Select(f => Unit.Match(f.Name)).Where(m => m.Success).GroupBy(m => m.Groups[2].Value).Select(g => new Dictionary<string, object> { ["field"] = g.Key, ["by"] = g.Select(m => m.Groups[1].Value.ToLowerInvariant()).OrderByDescending(u => Array.IndexOf(Units, u)).ToArray() }).ToArray();
                case "sort": return In(p, "rows").Concat(In(p, "columns")).Select(f => new Dictionary<string, object> { ["field"] = f.Name, ["order"] = Orders.Of(f.AutoSortOrder), ["by"] = f.AutoSortField }).ToArray();
            }
            throw new StepError("InvalidArgument", "Unknown: pivot table " + what);
        }

        /// <summary>The chosen items of a filter, or null for all of them.</summary>
        static object Shown(Excel.PivotField f)
        {
            if (!f.EnableMultiplePageItems)
            {
                string page = f.CurrentPage is string s ? s : ((Excel.PivotItem)(object)f.CurrentPage).Name;
                return page == "(All)" ? null : new object[] { page };
            }
            var items = ((Excel.PivotItems)(object)f.PivotItems(Skip)).Cast<Excel.PivotItem>().ToList();
            var on = items.Where(i => i.Visible).Select(i => (object)i.Name).ToArray();
            return on.Length == items.Count ? null : on;
        }

        void PivotSet(Excel.PivotTable p, string what, object v)
        {
            switch (what)
            {
                case "name": p.Name = (string)v; return;
                case "style": p.TableStyle2 = v; return;
                case "layout": p.RowAxisLayout((Excel.XlLayoutRowType)new Words { ["compact"] = 0, ["tabular"] = 1, ["outline"] = 2 }[(string)v, "layout"]); return;
                case "repeatLabels": p.RepeatAllLabels((bool)v ? Excel.XlPivotFieldRepeatLabels.xlRepeatLabels : Excel.XlPivotFieldRepeatLabels.xlDoNotRepeatLabels); return;
                case "grandRows": p.ColumnGrand = (bool)v; return;     // the row at the bottom. Excel calls it the total of the columns
                case "grandColumns": p.RowGrand = (bool)v; return;
                case "subtotals": foreach (var f in In(p, "rows").Concat(In(p, "columns"))) f.Subtotals[1] = (bool)v; return;
                case "source": p.ChangePivotCache(Cache(v)); return;
            }
            throw new StepError("InvalidArgument", "Unknown: pivot table " + what);
        }

        static Excel.PivotField Field(Excel.PivotTable p, string name)
        {
            foreach (Excel.PivotField f in (Excel.PivotFields)(object)p.PivotFields(Skip)) if (Same(f.Name, name) || Same(f.SourceName, name)) return f;
            throw new StepError("ItemNotFound", "The data of this pivot table has no column named " + name);
        }

        /// <summary>Gives the rows, columns, filters or values of a pivot table exactly these fields, in this order. What was right already stays as it is.</summary>
        static void Fields(Excel.PivotTable p, string place, List<Dictionary<string, object>> want)
        {
            if (place == "values")
            {
                var found = want.Select(w => Field(p, Text(w, "field"))).ToList();  // first look whether all of them exist
                string How(Dictionary<string, object> w) => Text(w, "function") ?? "Sum";
                var there = In(p, place).ToList();
                var mine = new Excel.PivotField[want.Count];  // the same column can be in there twice: as an amount, and as a share
                foreach (bool named in new[] { true, false })
                    for (int i = 0; i < want.Count; i++)
                        if (mine[i] == null && (mine[i] = there.FirstOrDefault(d => Same(d.SourceName, found[i].SourceName) && (int)d.Function == Sums[How(want[i]), "function"] && (!named || Text(want[i], "name") != null && Same(d.Name.Trim(), Text(want[i], "name").Trim())))) != null) there.Remove(mine[i]);
                foreach (var f in there)
                    try { f.Orientation = Excel.XlPivotFieldOrientation.xlHidden; }
                    catch (COMException e) when (!Bridge.IsBusy(e) && !p.TableRange2.Worksheet.ProtectContents) { ((Excel.PivotItem)((Excel.PivotField)(object)p.DataPivotField).PivotItems(f.Name)).Visible = false; }  // Excel only takes a calculated field away like this
                for (int i = 0; i < want.Count; i++)
                {
                    var w = want[i];
                    var f = mine[i] ?? p.AddDataField(found[i], Skip, (Excel.XlConsolidationFunction)Sums[How(w), "function"]);
                    string name = Text(w, "name");
                    if (name != null && f.Name != name) f.Caption = p.PivotFields(Skip) is Excel.PivotFields all && all.Cast<Excel.PivotField>().Any(x => Same(x.Name, name)) ? name + " " : name;  // it may not have the name of a column
                    ShowAs(p, f, w);
                    if (Text(w, "format") != null) f.NumberFormat = Text(w, "format");
                    if (want.Count > 1) f.Position = i + 1;
                }
                return;
            }
            var to = (Excel.XlPivotFieldOrientation)Places[place, "place"];
            var fields = want.Select(w => Field(p, Text(w, "field"))).ToList();
            foreach (var f in In(p, place)) if (!fields.Any(x => x.Name == f.Name)) f.Orientation = Excel.XlPivotFieldOrientation.xlHidden;
            for (int i = 0; i < fields.Count; i++)
            {
                var f = fields[i];
                if (f.Orientation != to) { f.Orientation = to; f.ClearAllFilters(); }  // Excel remembers what was hidden before
                if ((int)Num((object)f.Position) != i + 1) f.Position = i + 1;
                if (!want[i].TryGetValue("items", out object items)) continue;
                f.ClearAllFilters();
                if (!(items is object[] some)) continue;
                var names = new HashSet<string>(some.Select(Say), StringComparer.CurrentCultureIgnoreCase);
                var all = ((Excel.PivotItems)(object)f.PivotItems(Skip)).Cast<Excel.PivotItem>().ToList();
                if (!all.Any(x => names.Contains(x.Name))) throw new StepError("ItemNotFound", f.Name + " has none of these: " + string.Join(", ", names) + ". It has: " + string.Join(", ", all.Take(40).Select(x => x.Name)));
                if (place == "filters") f.EnableMultiplePageItems = true;
                foreach (var x in all) if (!names.Contains(x.Name)) x.Visible = false;  // not with ManualUpdate: on a sheet that is not in front the table then stays empty
            }
        }

        static readonly Words Shares = new Words
        {
            ["percent_of_total"] = (int)Excel.XlPivotFieldCalculation.xlPercentOfTotal, ["percent_of_row"] = (int)Excel.XlPivotFieldCalculation.xlPercentOfRow, ["percent_of_column"] = (int)Excel.XlPivotFieldCalculation.xlPercentOfColumn,
            ["percent_of_parent_row"] = (int)Excel.XlPivotFieldCalculation.xlPercentOfParentRow, ["percent_of_parent_column"] = (int)Excel.XlPivotFieldCalculation.xlPercentOfParentColumn,
            ["percent_of"] = (int)Excel.XlPivotFieldCalculation.xlPercentOf, ["difference_from"] = (int)Excel.XlPivotFieldCalculation.xlDifferenceFrom, ["percent_difference_from"] = (int)Excel.XlPivotFieldCalculation.xlPercentDifferenceFrom,
            ["running_total"] = (int)Excel.XlPivotFieldCalculation.xlRunningTotal, ["percent_running_total"] = (int)Excel.XlPivotFieldCalculation.xlPercentRunningTotal,
            ["rank_up"] = (int)Excel.XlPivotFieldCalculation.xlRankAscending, ["rank_down"] = (int)Excel.XlPivotFieldCalculation.xlRankDecending,
        };
        static readonly HashSet<string> WithItem = new HashSet<string> { "percent_of", "difference_from", "percent_difference_from" }, WithField = new HashSet<string>(WithItem) { "running_total", "percent_running_total", "rank_up", "rank_down" };

        static string ShownAs(Excel.PivotField f, out object of, out object item)
        {
            of = item = null;
            if (f.Calculation == Excel.XlPivotFieldCalculation.xlNoAdditionalCalculation) return null;
            string how = Shares.Of((int)f.Calculation);
            string Name(Func<object> get) { try { object v = get(); return v as string ?? Get(v, "Name") as string; } catch (COMException e) when (!Bridge.IsBusy(e)) { return null; } }
            if (WithField.Contains(how)) of = Name(() => f.BaseField);
            if (WithItem.Contains(how)) item = Name(() => f.BaseItem);
            return how;
        }

        static void ShowAs(Excel.PivotTable p, Excel.PivotField f, Dictionary<string, object> w)
        {
            string how = Text(w, "show_as"), of = Text(w, "base_field");
            if (how == null)
            {
                if (f.Calculation != Excel.XlPivotFieldCalculation.xlNoAdditionalCalculation) f.Calculation = Excel.XlPivotFieldCalculation.xlNoAdditionalCalculation;
                return;
            }
            try
            {
                f.Calculation = (Excel.XlPivotFieldCalculation)Shares[how, "show_as"];
                if (WithField.Contains(how)) f.BaseField = Field(p, of ?? "").Name;
                if (WithItem.Contains(how)) f.BaseItem = Text(w, "base_item") ?? "(previous)";
            }
            catch (COMException e) when (!Bridge.IsBusy(e)) { throw new StepError("InvalidArgument", "Excel cannot show " + f.Name + " as " + how + (of == null ? "" : ". The field " + of + " must be in the rows or columns" + (Text(w, "base_item") == null ? "" : ", with an item named " + Text(w, "base_item")))); }
        }

        // ---------- pivot tables: dates by month, own calculations, sorting ----------
        static readonly Words Orders = new Words { ["ascending"] = 1, ["descending"] = 2, ["manual"] = -4135 };
        static readonly string[] Units = { "seconds", "minutes", "hours", "days", "months", "quarters", "years" };  // in the order of Excel
        static readonly Regex Unit = new Regex(@"^(Days|Months|Quarters|Years) \((.+)\)$");

        /// <summary>Groups a column with dates: [[years, the name of its field], [months, …]], the largest first. With no units it takes the groups away.</summary>
        static object Group(Excel.PivotTable p, string name, object[] by)
        {
            var source = Field(p, name);
            bool Mine(Excel.PivotField x) => x.Name == source.Name || Unit.Match(x.Name) is Match m && m.Success && Same(m.Groups[2].Value, source.Name);
            var f = In(p, "rows").Concat(In(p, "columns")).FirstOrDefault(Mine);
            bool added = f == null;
            if (added) { source.Orientation = Excel.XlPivotFieldOrientation.xlRowField; f = source; }
            var cell = Part(f.DataRange, 0, 0, 1, 1);
            if (by == null) { cell.Ungroup(); return new object[0]; }
            var units = by.Cast<string>().ToList();
            try { cell.Group(true, true, 1, Units.Select(u => (object)units.Contains(u)).ToArray()); }  // without the 1 Excel looks at no units and makes months
            catch (COMException e) when (!Bridge.IsBusy(e) && !p.TableRange2.Worksheet.ProtectContents) { if (added) source.Orientation = Excel.XlPivotFieldOrientation.xlHidden; throw new StepError("InvalidArgument", "Excel cannot group " + name + " by date. Every row of that column needs a real date: no blank cells and no text"); }
            var names = In(p, "all").Select(x => x.Name).ToList();
            var large = Units.Reverse().Where(units.Contains).ToList();  // older versions call them Years and Quarters, and the smallest keeps the name of the column
            return large.Select(u => new object[] { u, names.Find(n => Same(n, u + " (" + source.Name + ")")) ?? names.Find(n => Same(n, u)) ?? (u == large.Last() ? source.Name : throw new StepError("InvalidArgument", "Excel did not group " + name + " by " + string.Join(", ", units))) }).ToArray();
        }

        static void Calculated(Excel.PivotTable p, string name, string formula)
        {
            var all = p.CalculatedFields();
            var f = ((System.Collections.IEnumerable)(object)all).Cast<Excel.PivotField>().FirstOrDefault(x => Same(x.Name, name));
            if (formula == null) { f?.Delete(); return; }
            try
            {
                if (f != null) f.StandardFormula = formula;
                else if (all.Add(name, formula, true) == null) throw new StepError("InvalidFormula", "");
            }
            catch (Exception e) when (e is StepError || e is COMException c && !Bridge.IsBusy(c)) { throw new StepError("InvalidFormula", "Excel does not accept the calculated field " + name + ": " + formula + ". It can use the columns of the data, in quotes when a name has a space ('Net sales'-Cost), numbers and simple functions, but no cells"); }
        }

        static void SortItems(Excel.PivotTable p, Excel.PivotField f, string order, string by)
        {
            string on = by == null || Same(by, f.Name) ? f.Name : (In(p, "values").FirstOrDefault(v => Same(v.Name.Trim(), by.Trim()) || Same(v.SourceName, by)) ?? throw new StepError("ItemNotFound", by + " is not one of the values of this pivot table")).Name;
            f.AutoSort(order == "descending" ? 2 : 1, on);
            if (order == "manual") f.AutoSort(Orders["manual"], f.Name);
        }

        // ---------- shapes, pictures and slicers ----------
        static readonly Words ShapeKinds = new Words { ["shape"] = 1, ["group"] = 6, ["control"] = 8, ["line"] = 9, ["picture"] = 13, ["text"] = 17, ["diagram"] = 24, ["slicer"] = 25, ["icon"] = 28 };

        static IEnumerable<Excel.Shape> Shapes(Excel.Worksheet s) => s.Shapes.Cast<Excel.Shape>().Where(x => (int)x.Type != 3 && (int)x.Type != 4 && !IsArrow(x));  // no charts and no notes

        /// <summary>The arrow of a dropdown in a cell counts as a shape too, once its cell was selected. It has no place.</summary>
        static bool IsArrow(Excel.Shape x)
        {
            if ((int)x.Type != 8) return false;
            try { return x.TopLeftCell == null; }
            catch (COMException) { return true; }
        }

        static object ShapeGet(Excel.Shape s, string p)
        {
            switch (p)
            {
                case "name": return s.Name;
                case "kind": return ShapeKinds.Of((int)s.Type);
                case "cells": return Local(s.TopLeftCell) + ":" + Local(s.BottomRightCell);
                case "text": return (int)s.Type == 1 || (int)s.Type == 17 ? s.TextFrame2.TextRange.Text : null;
            }
            throw new StepError("InvalidArgument", "Unknown: shape " + p);
        }

        /// <summary>content: the text, or a picture as base64. place: the cells it covers, or the cell it starts in.</summary>
        static object AddShape(Excel.Worksheet s, string kind, string content, string place)
        {
            var at = Range(s, place);
            float left = (float)Num((object)at.Left), top = (float)Num((object)at.Top), width = (float)Num((object)at.Width) - 1, height = (float)Num((object)at.Height) - 1;
            bool cell = Num((object)at.CountLarge) == 1;
            if (kind == "text")
            {
                var box = s.Shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, left, top, cell ? 200 : width, cell ? 60 : height);
                box.TextFrame2.TextRange.Text = content;
                return box;
            }
            string file = Path.Combine(Path.GetTempPath(), "claude-" + Guid.NewGuid().ToString("N") + ".img");
            try
            {
                File.WriteAllBytes(file, Convert.FromBase64String(content));
                var x = s.Shapes.AddPicture(file, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue, left, top, -1, -1);  // in the workbook, in its own size
                x.LockAspectRatio = Office.MsoTriState.msoTrue;
                if (!cell) { if (x.Width / x.Height > width / height) x.Width = width; else x.Height = height; }
                return x;
            }
            finally { File.Delete(file); }
        }

        object AddSlicer(Excel.Worksheet s, object of, string field, string place)
        {
            var at = Range(s, place);
            var cache = book.SlicerCaches.Add2(of, of is Excel.PivotTable p ? Field(p, field).Name : Column((Excel.ListObject)of, field).Name, Skip, Skip);
            var slicer = cache.Slicers.Add(s, Skip, Skip, field, (object)at.Top, (object)at.Left, Skip, Skip);
            if (Num((object)at.CountLarge) > 1) { slicer.Width = Num((object)at.Width) - 1; slicer.Height = Num((object)at.Height) - 1; }
            return slicer.Shape;
        }

        static void ShapeSet(Excel.Shape s, string p, object v)
        {
            switch (p)
            {
                case "name": s.Name = (string)v; return;
                case "text": s.TextFrame2.TextRange.Text = (string)v; return;
                case "fill": if ("none".Equals(v)) s.Fill.Visible = Office.MsoTriState.msoFalse; else { s.Fill.Visible = Office.MsoTriState.msoTrue; s.Fill.Solid(); s.Fill.ForeColor.RGB = Colour(v); } return;
                case "border": if ("none".Equals(v)) s.Line.Visible = Office.MsoTriState.msoFalse; else { s.Line.Visible = Office.MsoTriState.msoTrue; s.Line.ForeColor.RGB = Colour(v); } return;
                case "color": s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Colour(v); return;
                case "size": s.TextFrame2.TextRange.Font.Size = (float)Num(v); return;
                case "bold": s.TextFrame2.TextRange.Font.Bold = (bool)v ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse; return;
                case "place":
                    var at = Range((Excel.Worksheet)(object)s.Parent, (string)v);
                    s.Left = (float)Num((object)at.Left); s.Top = (float)Num((object)at.Top);
                    if (Num((object)at.CountLarge) == 1) return;
                    bool picture = (int)s.Type == 13;  // keeps its proportions
                    float width = (float)Num((object)at.Width) - 1, height = (float)Num((object)at.Height) - 1;
                    if (!picture) { s.LockAspectRatio = Office.MsoTriState.msoFalse; s.Width = width; s.Height = height; }
                    else if (s.Width / s.Height > width / height) s.Width = width; else s.Height = height;
                    return;
            }
            throw new StepError("InvalidArgument", "Unknown: shape " + p);
        }
    }
}

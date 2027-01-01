using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ClaudeXDatabricks
{
    /// <summary>What went wrong, for the page. Code is one of the words that friendly() in app.js knows.</summary>
    sealed class StepError : Exception
    {
        public readonly string Code;
        public StepError(string code, string text) : base(text) { Code = code; }
    }

    /// <summary>
    /// Everything the page can ask Excel to do, one short step at a time (pane/bridge.js sends them). Rows and columns count
    /// from 0 here and from 1 in Excel. The page has no other way into Excel: it cannot run macros, and a file is only opened to copy
    /// sheets from it (SheetsFrom).
    /// </summary>
    sealed partial class Steps
    {
        const string Setup = "urn:claude-x-databricks";
        const double Longest = 8000;  // Excel refuses a block of cells that holds a longer text, so those go one by one
        static readonly Regex Key = new Regex(@"Claude x Databricks (\w+)");
        static readonly object Skip = Type.Missing;

        readonly Excel.Application app;
        readonly Excel.Workbook book;
        readonly Excel.Window window;
        readonly Dictionary<int, object> made;  // what the steps of this run made, by number

        public Steps(Excel.Application app, Excel.Workbook book, Excel.Window window, Dictionary<int, object> made)
        {
            this.app = app; this.book = book; this.window = window; this.made = made;
        }

        /// <summary>Steps that only look. All others change something, see Bridge.</summary>
        public static readonly HashSet<string> Reads = new HashSet<string>
        {
            "book.get", "sheets", "sheet", "tables", "table", "names", "chart.active", "selection", "cell.active", "setup.get", "sheet.get", "range", "range.at",
            "used", "find", "errors", "charts", "chart", "activate", "range.get", "cell", "row", "column", "last.row", "offset", "resized", "intersection", "below",
            "after", "entire.column", "filled", "merged", "looks.get", "sheet.of", "select", "picture", "table.get", "table.range", "table.header", "table.body",
            "table.total", "chart.get", "chart.picture", "series",
        };
        static Steps() { Reads.UnionWith(MoreReads); Reads.UnionWith(FormulaReads); Reads.UnionWith(SlideReads); }

        public object Do(string step, object on, object[] a)
        {
            var ws = on as Excel.Worksheet; var r = on as Excel.Range; var t = on as Excel.ListObject; var c = on as Excel.ChartObject;
            switch (step)
            {
                // ---------- workbook ----------
                case "book.get": return a.Select(p => BookGet((string)p)).ToArray();
                case "book.calculation": app.Calculation = (string)a[0] == "Manual" ? Excel.XlCalculation.xlCalculationManual : (string)a[0] == "Automatic" ? Excel.XlCalculation.xlCalculationAutomatic : Excel.XlCalculation.xlCalculationSemiautomatic; return true;
                case "sheets": return List(book.Worksheets.Cast<Excel.Worksheet>(), a, SheetGet);
                case "sheet": return Sheet(a[0], Yes(a, 1));
                case "sheet.add": return AddSheet((string)a[0]);
                case "tables": return List(Tables(on), a, TableGet);
                case "table": return Table((string)a[0], Yes(a, 1));
                case "names": return List(Names(book), a, NameGet);
                case "chart.active": return ActiveChart();
                case "selection": return Selection();
                case "cell.active": Selection(); return window.ActiveCell;
                case "setup.get": return ReadSetup();
                case "setup.set": WriteSetup((string)a[0]); return true;

                // ---------- sheet ----------
                case "sheet.get": return a.Select(p => SheetGet(ws, (string)p)).ToArray();
                case "range": return Range(ws, a[0]);
                case "range.at": return Area(ws, Int(a, 0) + 1, Int(a, 1) + 1, Int(a, 2), Int(a, 3));
                case "used": return ws.UsedRange;
                case "find": return Scan(ws, (v, f) => Holds(Say(v), (string)a[0]) || Holds(f, (string)a[0]), 100);
                case "errors": return Errors(ws, (string)a[0] == "Formulas");
                case "charts": return List(((Excel.ChartObjects)(object)ws.ChartObjects(Skip)).Cast<Excel.ChartObject>(), a, ChartGet);
                case "chart": return Chart(ws, (string)a[0], Yes(a, 1));
                case "chart.add": return AddChart(ws, (string)a[0], Made<Excel.Range>(a, 1), (string)a[2]);
                case "table.add": return ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, a[0] is string at ? Range(ws, at) : Made<Excel.Range>(a, 0), Skip, Yes(a, 1) ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo, Skip);
                case "freeze": Freeze(ws, Int(a, 0), a.Length > 1 ? Int(a, 1) : 0); return true;
                case "activate": InFront(); ws.Activate(); return true;
                case "sheet.delete": ws.Delete(); return true;
                case "protect": ws.Protect(); return true;
                case "unprotect": ws.Unprotect(""); return true;  // with a password it stays protected. Without the "", Excel would ask for it in a window

                // ---------- range ----------
                case "range.get": return a.Select(p => RangeGet(r, (string)p)).ToArray();
                case "range.set": Fill(r, a[1], (string)a[0] == "formulasR1C1"); return true;
                case "range.look": Look(r, (string)a[0], a[1]); return true;
                case "border": Border(r, (string)a[0], (string)a[1], a.Length > 2 ? (string)a[2] : null, a.Length > 3 ? (string)a[3] : null); return true;
                case "looks.get": return a.ToDictionary(p => (string)p, p => (object)Blocks(r, x => Look(x, (string)p)));
                case "looks.set": Restore(r, (Dictionary<string, object>)a[0]); return true;
                case "cell": return Part(r, Int(a, 0), Int(a, 1), 1, 1);
                case "row": return Part(r, Int(a, 0), 0, 1, r.Columns.Count);
                case "column": return Part(r, 0, Int(a, 0), r.Rows.Count, 1);
                case "last.row": return Part(r, r.Rows.Count - 1, 0, 1, r.Columns.Count);
                case "offset": return Part(r, Int(a, 0), Int(a, 1), r.Rows.Count, r.Columns.Count);
                case "resized": return Part(r, 0, 0, r.Rows.Count + Int(a, 0), r.Columns.Count + Int(a, 1));
                case "below": return Part(r, r.Rows.Count, 0, Int(a, 0), r.Columns.Count);
                case "after": return Part(r, 0, r.Columns.Count, r.Rows.Count, Int(a, 0));
                case "intersection": return app.Intersect(r, Made<Excel.Range>(a, 0)) ?? throw new StepError("ItemNotFound", "The two ranges have no cell in common");
                case "entire.column": return r.EntireColumn;
                case "filled": return Filled(r ?? ws.Cells);
                case "merged": return Merged(r);
                case "sheet.of": return r != null ? r.Worksheet : (Excel.Worksheet)(object)t.Parent;
                case "clear": if (Yes(a, 0)) r.ClearContents(); else r.Clear(); return true;
                case "insert": app.CutCopyMode = 0; Insert(r, Yes(a, 0)); return true;
                case "select": InFront(); app.Goto(r, false); return true;
                case "merge": r.Merge(); return true;
                case "autofit": r.Columns.AutoFit(); return true;
                case "picture": return Picture.Of(r);

                // ---------- table ----------
                case "table.get": return a.Select(p => TableGet(t, (string)p)).ToArray();
                case "table.set": TableSet(t, (string)a[0], a[1]); return true;
                case "table.range": return t.Range;
                case "table.header": return t.HeaderRowRange ?? throw new StepError("ItemNotFound", "The table has no header row");
                case "table.body": return Body(t);
                case "table.total": return Column(t, a[0]).Total;
                case "table.resize": t.Resize(Made<Excel.Range>(a, 0)); return true;
                case "table.delete": t.Delete(); return true;
                case "column.add": t.ListColumns.Add(Skip); return true;
                case "column.delete": Column(t, a[0]).Delete(); return true;
                case "filter": Filter(t.Range, Column(t, a[0]).Index, (Dictionary<string, object>)a[1]); return true;
                case "filter.clear": if (t.AutoFilter != null && t.AutoFilter.FilterMode) t.AutoFilter.ShowAllData(); return true;

                // ---------- chart ----------
                case "chart.get": return a.Select(p => ChartGet(on, (string)p)).ToArray();
                case "chart.set": ChartSet(c, (string)a[0], a[1]); return true;
                case "chart.data": c.Chart.SetSourceData(Made<Excel.Range>(a, 0), PlotBy((string)a[1])); return true;
                case "chart.place": Place(c, (string)a[0], a.Length > 1 ? (string)a[1] : null); return true;
                case "chart.picture": return Picture.Of(c);
                case "chart.delete": c.Delete(); return true;
                case "series": return List(Series(c.Chart), a, (s, p) => ((Excel.Series)s).Name);
                case "series.set": SeriesSet((Excel.Series)on, (string)a[0], a[1]); return true;
            }
            return More(step, on, a);
        }

        // ---------- small helpers ----------
        static int Int(object[] a, int i) => (int)(double)a[i];
        static bool Yes(object[] a, int i) => a.Length > i && true.Equals(a[i]);
        static bool Mixed(object v) => v == null || v is DBNull;  // Excel's answer when the cells of a range differ
        static bool Holds(string text, string part) => text != null && text.IndexOf(part, StringComparison.CurrentCultureIgnoreCase) >= 0;
        static string Say(object v) => v is double d ? Json.Number(d) : v is bool b ? (b ? "TRUE" : "FALSE") : (string)v;
        static double Num(object v) => Convert.ToDouble(v, CultureInfo.InvariantCulture);

        T Made<T>(object[] a, int i) where T : class
        {
            made.TryGetValue(Int(a, i), out object o);
            return o as T ?? throw new StepError("ItemNotFound", "The step refers to something that is not there");
        }

        /// <summary>A list for the page: for every item its number, to use it in later steps, and what was asked about it.</summary>
        object List<T>(IEnumerable<T> items, object[] props, Func<T, string, object> get)
        {
            var rows = new List<object>();
            foreach (T x in items)
            {
                int n = -1 - made.Count;
                made[n] = x;
                rows.Add(new object[] { n }.Concat(props.Select(p => get(x, (string)p))).ToArray());
            }
            return rows;
        }

        /// <summary>Do this without the user's macros running because of it.</summary>
        void Quietly(Action work)
        {
            bool was = app.EnableEvents;
            app.EnableEvents = false;
            try { work(); } finally { app.EnableEvents = was; }
        }

        static void Show(object sheet)
        {
            if (sheet is Excel.Worksheet w) w.Activate();
            else if (sheet is Excel.Chart c) c.Activate();
        }

        /// <summary>Excel can only select in the workbook that is in front.</summary>
        void InFront()
        {
            var now = app.ActiveWindow;
            if (now == null || now.Hwnd != window.Hwnd) throw new StepError("InactiveWorkbook", "Another workbook is in front");
        }

        // ---------- workbook ----------
        object BookGet(string p)
        {
            switch (p)
            {
                case "name": return book.Name;
                case "protected": return book.ProtectStructure;
                case "calculationMode": return app.Calculation == Excel.XlCalculation.xlCalculationManual ? "Manual" : app.Calculation == Excel.XlCalculation.xlCalculationAutomatic ? "Automatic" : "AutomaticExceptTables";
            }
            throw new StepError("InvalidArgument", "Unknown: workbook " + p);
        }

        /// <summary>By name, by place (from 1), or the one that is open when there is no name.</summary>
        Excel.Worksheet Sheet(object which, bool orNull)
        {
            if (which == null) return (object)window.ActiveSheet as Excel.Worksheet ?? throw new StepError("InvalidSelection", "A chart sheet is open. Go to a sheet with cells first");
            if (which is double n) return (Excel.Worksheet)(object)book.Worksheets[(int)n];
            foreach (Excel.Worksheet s in book.Worksheets) if (string.Equals(s.Name, (string)which, StringComparison.CurrentCultureIgnoreCase)) return s;
            return orNull ? null : throw new StepError("ItemNotFound", "There is no sheet named " + which);
        }

        object AddSheet(string name)
        {
            object open = book.ActiveSheet, last = book.Sheets[book.Sheets.Count];
            Excel.Worksheet s = null;
            Quietly(() =>
            {
                s = (Excel.Worksheet)(object)book.Worksheets.Add(Skip, last, Skip, Skip);
                try { s.Name = name; }
                catch { s.Delete(); throw; }
                finally { Show(open); }  // Excel opens a new sheet at once; the user stays where they are
            });
            return s;
        }

        /// <summary>Names of the whole workbook, without those of one sheet and damaged ones.</summary>
        static IEnumerable<Excel.Name> Names(Excel.Workbook book) => book.Names.Cast<Excel.Name>().Where(n =>
        {
            try { return n.Name.IndexOf('!') < 0 && (object)n.RefersTo is string; } catch (COMException e) when (!Bridge.IsBusy(e)) { return false; }
        });

        static object NameGet(Excel.Name n, string p) => p == "name" ? n.Name : p == "formula" ? (object)n.RefersTo : n.Visible;

        object ActiveChart()
        {
            var chart = book.ActiveChart;
            return chart == null ? null : chart.Parent as Excel.ChartObject ?? (object)chart;  // on a sheet, or a sheet of its own
        }

        Excel.Range Selection() => (object)window.Selection as Excel.Range ?? throw new StepError("InvalidSelection", "The selection is not a range of cells");

        // ---------- the setup of the auto tables, kept inside the workbook ----------
        List<Office.CustomXMLPart> SetupParts() => book.CustomXMLParts.SelectByNamespace(Setup).Cast<Office.CustomXMLPart>().ToList();  // a copy: Excel's own list takes in a part that is added later as well

        string ReadSetup()
        {
            var parts = SetupParts();
            return parts.Count > 0 ? XElement.Parse(parts[0].XML).Value : null;
        }

        void WriteSetup(string json)
        {
            var old = SetupParts();
            book.CustomXMLParts.Add(new XElement(XName.Get("setup", Setup), json).ToString(SaveOptions.DisableFormatting), Skip);
            foreach (var part in old) part.Delete();
            book.Saved = false;  // Excel does not notice this change by itself, and would not ask to save
        }

        // ---------- sheet ----------
        object SheetGet(Excel.Worksheet s, string p)
        {
            switch (p)
            {
                case "name": return s.Name;
                case "visibility": return s.Visible == Excel.XlSheetVisibility.xlSheetVisible ? "Visible" : s.Visible == Excel.XlSheetVisibility.xlSheetHidden ? "Hidden" : "VeryHidden";
                case "protected": return s.ProtectContents;
                case "position": return s.Index;
                case "tabColor": object tab = s.Tab.Color; return tab is bool || Num((object)s.Tab.ColorIndex) == None ? "none" : tab;
                case "gridlines": return View(s).DisplayGridlines;
                case "filter": return s.AutoFilterMode ? Local(s.AutoFilter.Range) : null;
                case "isFiltered": return s.FilterMode;
                case "circular": return s.CircularReference is Excel.Range loop ? Local(loop) : null;
            }
            throw new StepError("InvalidArgument", "Unknown: sheet " + p);
        }

        static Excel.Range Range(Excel.Worksheet s, object address)
        {
            if (address == null) return s.Cells;
            if (address is string more && more.Contains(","))  // "A1,C3": Excel wants the separator of the user between the two
            {
                Own(s.Application, out _, out string list);
                if (list != ",") address = Regex.Replace(more, "'[^']*'|,", m => m.Value == "," ? list : m.Value);
            }
            try { return s.Range[address, Skip]; }
            catch (COMException e) when (!Bridge.IsBusy(e)) { throw new StepError("InvalidArgument", "“" + address + "” is not a range of cells"); }
        }

        static Excel.Range Area(Excel.Worksheet s, int row, int column, int rows, int columns)
        {
            if (rows < 1 || columns < 1 || row < 1 || column < 1) throw new StepError("InvalidArgument", "The range has no cells");
            if (row + rows - 1 > s.Rows.Count || column + columns - 1 > s.Columns.Count) throw new StepError("InvalidArgument", "There is no room: the sheet ends before that");
            object from = s.Cells[row, column], to = s.Cells[row + rows - 1, column + columns - 1];
            return s.Range[from, to];
        }

        static Excel.Range Part(Excel.Range r, int row, int column, int rows, int columns) => Area(r.Worksheet, r.Row + row, r.Column + column, rows, columns);
        static Excel.Range Part(Excel.Range r, object[] block) => Part(r, Int(block, 0), Int(block, 1), Int(block, 2), Int(block, 3));

        void Freeze(Excel.Worksheet s, int rows, int columns)
        {
            object open = book.ActiveSheet;
            Quietly(() =>
            {
                s.Activate();
                try
                {
                    window.FreezePanes = false;
                    window.ScrollRow = 1; window.ScrollColumn = 1;
                    window.SplitColumn = columns; window.SplitRow = rows;
                    window.FreezePanes = rows > 0 || columns > 0;
                }
                finally { Show(open); }
            });
        }

        // ---------- reading cells ----------
        object RangeGet(Excel.Range r, string p)
        {
            switch (p)
            {
                case "address": return Address(r);
                case "rowIndex": return r.Row - 1;
                case "columnIndex": return r.Column - 1;
                case "rowCount": return r.Rows.Count;
                case "columnCount": return r.Columns.Count;
                case "cellCount": return Num((object)r.CountLarge);
                case "values": return Values(r);
                case "formulas": return Formulas(r, false);
                case "formulasR1C1": return Formulas(r, true);
                case "text": return Texts(r);
                case "numberFormat":
                    var formats = new object[r.Rows.Count, r.Columns.Count];
                    foreach (object[] b in Blocks(r, x => Look(x, "numberFormat"))) for (int i = 0; i < (int)b[2]; i++) for (int j = 0; j < (int)b[3]; j++) formats[(int)b[0] + i, (int)b[1] + j] = b[4];
                    return formats;
                case "columnWidth": return (object)r.ColumnWidth;
            }
            throw new StepError("InvalidArgument", "Unknown: range " + p);
        }

        static string Address(Excel.Range r)
        {
            string name = r.Worksheet.Name;
            string sheet = (Regex.IsMatch(name, @"^[A-Za-z_][A-Za-z0-9_.]*$") && !Regex.IsMatch(name, @"^[A-Za-z]{1,3}\d+$") ? name : "'" + name.Replace("'", "''") + "'") + "!";
            return string.Join(",", r.Areas.Cast<Excel.Range>().Select(x => sheet + x.Address[false, false, Excel.XlReferenceStyle.xlA1, Skip, Skip]));
        }

        /// <summary>What Excel gives for one cell or many, always as a block that starts at 0.</summary>
        static object[,] Grid(object v, Func<object, object> each)
        {
            if (!(v is object[,] cells)) return new[,] { { each(v) } };
            int r0 = cells.GetLowerBound(0), c0 = cells.GetLowerBound(1);
            var grid = new object[cells.GetLength(0), cells.GetLength(1)];
            for (int i = 0; i < grid.GetLength(0); i++) for (int j = 0; j < grid.GetLength(1); j++) grid[i, j] = each(cells[r0 + i, c0 + j]);
            return grid;
        }

        static object[,] Values(Excel.Range r) => Grid((object)r.Value2, v => v == null ? "" : v is int code ? ErrorText(code) : v);

        static string ErrorText(int code)  // numbers in cells are always doubles, so a whole number is an error
        {
            switch (code & 0xFFFF)
            {
                case 2000: return "#NULL!";
                case 2007: return "#DIV/0!";
                case 2015: return "#VALUE!";
                case 2023: return "#REF!";
                case 2029: return "#NAME?";
                case 2036: return "#NUM!";
                case 2042: return "#N/A";
                case 2043: return "#GETTING_DATA";
                case 2045: return "#SPILL!";
                case 2046: return "#CONNECT!";
                case 2047: return "#BLOCKED!";
                case 2048: return "#UNKNOWN!";
                case 2049: return "#FIELD!";
                case 2050: return "#CALC!";
                default: return "#ERROR!";
            }
        }

        /// <summary>Formulas where there are any, the plain value in every other cell, and "" in a cell that shows a result of a formula beside it: writing that back would break it.</summary>
        static object[,] Formulas(Excel.Range r, bool r1c1)
        {
            var cells = Values(r);
            object has = r.HasFormula, spills = Late(r, "HasSpill");
            bool spilled = Mixed(spills) ? spills is DBNull : (bool)spills, none = has is bool some && !some;
            if (none && !spilled) return cells;
            var f = new object[cells.GetLength(0), cells.GetLength(1)];
            if (none) f = Grid(Formula(r, r1c1), x => x); else Read(r, r1c1, f, 0, 0, f.GetLength(0), f.GetLength(1));
            for (int i = 0; i < cells.GetLength(0); i++)
                for (int j = 0; j < cells.GetLength(1); j++)
                    if (f[i, j] is string s && s.StartsWith("=", StringComparison.Ordinal)) cells[i, j] = spilled && Spilled(Part(r, i, j, 1, 1)) ? "" : s;
                    else if (spilled && "".Equals(f[i, j])) cells[i, j] = "";
            return cells;
        }

        /// <summary>Excel does not give the formulas of a block with a text of more than about 8,200 characters in it. Then in parts, until that text is alone.</summary>
        static void Read(Excel.Range r, bool r1c1, object[,] to, int row, int column, int rows, int columns)
        {
            var part = Part(r, row, column, rows, columns);
            if (false.Equals((object)part.HasFormula)) return;
            object[,] f;
            try { f = Grid(Formula(part, r1c1), x => x); }
            catch (COMException e) when (!Bridge.IsBusy(e) && (rows > 1 || columns > 1))
            {
                int half = Math.Max(rows, columns) / 2;
                Read(r, r1c1, to, row, column, rows >= columns ? half : rows, rows >= columns ? columns : half);
                Read(r, r1c1, to, rows >= columns ? row + half : row, rows >= columns ? column : column + half, rows >= columns ? rows - half : rows, rows >= columns ? columns : columns - half);
                return;
            }
            for (int i = 0; i < rows; i++) for (int j = 0; j < columns; j++) to[row + i, column + j] = f[i, j];
        }

        /// <summary>A cell that only shows a result of the formula next to it, such as =UNIQUE(…). Writing anything back there would break that formula.</summary>
        static bool Spilled(Excel.Range cell) => Late(cell, "HasSpill") is bool has && has && Late(cell, "SpillParent") is Excel.Range first && (first.Row != cell.Row || first.Column != cell.Column);

        static object[,] Texts(Excel.Range r)
        {
            var cells = Values(r);
            for (int i = 0; i < cells.GetLength(0); i++)
                for (int j = 0; j < cells.GetLength(1); j++)
                {
                    string s = "".Equals(cells[i, j]) ? "" : (object)Part(r, i, j, 1, 1).Text as string;
                    cells[i, j] = s == null || Regex.IsMatch(s, "^#+$") ? Say(cells[i, j]) : s;  // ##### in a narrow column
                }
            return cells;
        }

        // Formula2 came with the newer array formulas (UNIQUE, FILTER). With the older Formula, Excel would add @ to them
        static bool newer = true;
        static object Formula(Excel.Range r, bool r1c1)
        {
            if (newer)
                try { return LateCall(r, r1c1 ? "Formula2R1C1" : "Formula2", BindingFlags.GetProperty); }
                catch (Exception e) when (IsMissing(e)) { newer = false; }
            return r1c1 ? r.FormulaR1C1 : r.Formula;
        }

        static void SetFormula(Excel.Range r, object v, bool r1c1)
        {
            if (newer)
                try { LateCall(r, r1c1 ? "Formula2R1C1" : "Formula2", BindingFlags.SetProperty, v); return; }
                catch (Exception e) when (IsMissing(e)) { newer = false; }
            if (r1c1) r.FormulaR1C1 = v; else r.Formula = v;
        }

        /// <summary>Members that are newer than the Excel library this add-in is built with.</summary>
        public static Func<object, string, BindingFlags, object[], object> LateBinder = (o, name, how, args) => o.GetType().InvokeMember(name, how, null, o, args, CultureInfo.GetCultureInfo("en-US"));
        static object LateCall(object o, string name, BindingFlags how, params object[] args)
        {
            try { return LateBinder(o, name, how, args); }
            catch (TargetInvocationException e) when (e.InnerException != null) { throw e.InnerException; }
        }
        static object Late(object o, string name)
        {
            try { return LateCall(o, name, BindingFlags.GetProperty); } catch (Exception e) when (IsMissing(e)) { return false; }
        }
        static bool IsMissing(Exception e) => e is MissingMemberException || e is COMException c && ((uint)c.ErrorCode == 0x80020006 || (uint)c.ErrorCode == 0x80020003);

        /// <summary>The part of a range that holds something. Excel's own used range also counts cells that only have a colour.</summary>
        Excel.Range Filled(Excel.Range r)
        {
            var s = r.Worksheet;
            var used = app.Intersect(r, s.UsedRange);
            if (used == null) return null;
            int top = used.Row, left = used.Column, bottom = top + used.Rows.Count - 1, right = left + used.Columns.Count - 1;
            bool Any(int r1, int c1, int r2, int c2) => app.WorksheetFunction.CountA(Area(s, r1, c1, r2 - r1 + 1, c2 - c1 + 1)) > 0;
            // the smallest number for which the test holds; it holds for every higher one too
            int First(int low, int high, Func<int, bool> test) { while (low < high) { int mid = low + (high - low) / 2; if (test(mid)) high = mid; else low = mid + 1; } return low; }
            if (!Any(top, left, bottom, right)) return null;
            if (!Any(top, left, top, right)) top = First(top + 1, bottom, x => Any(top, left, x, right));
            if (!Any(bottom, left, bottom, right)) bottom = -First(-bottom + 1, -top, x => Any(-x, left, bottom, right));
            if (!Any(top, left, bottom, left)) left = First(left + 1, right, x => Any(top, left, bottom, x));
            if (!Any(top, right, bottom, right)) right = -First(-right + 1, -left, x => Any(top, -x, bottom, right));
            return Area(s, top, left, bottom - top + 1, right - left + 1);
        }

        // ---------- searching ----------
        static object Found(double count, List<object> areas) => count == 0 ? null : new Dictionary<string, object> { ["count"] = count, ["areas"] = areas };

        object Errors(Excel.Worksheet s, bool formulas)
        {
            if (!s.ProtectContents)
                try
                {
                    var areas = new List<object>();
                    double count = 0;
                    foreach (Excel.Range x in s.Cells.SpecialCells(formulas ? Excel.XlCellType.xlCellTypeFormulas : Excel.XlCellType.xlCellTypeConstants, Excel.XlSpecialCellsValue.xlErrors).Areas)
                    {
                        int rows = x.Rows.Count, columns = x.Columns.Count;
                        areas.Add(new object[] { x.Row - 1, x.Column - 1, rows, columns });
                        count += (double)rows * columns;
                    }
                    return Found(count, areas);
                }
                catch (COMException e) when (e.Message.IndexOf("No cells", StringComparison.OrdinalIgnoreCase) >= 0) { return null; }
                catch (COMException e) when (!Bridge.IsBusy(e)) { }
            return Scan(s, (v, f) => v is string text && Regex.IsMatch(text, @"^#[A-Z/0-9_]+[!?]?$") && f != null == formulas, int.MaxValue);
        }

        /// <summary>Goes through all cells of a sheet. The test gets the value and the formula, if there is one.</summary>
        static object Scan(Excel.Worksheet s, Func<object, string, bool> wanted, int most)
        {
            var used = s.UsedRange;
            int rows = used.Rows.Count, columns = used.Columns.Count, step = Math.Max(1, 50000 / columns);
            var areas = new List<object>();
            double count = 0;
            for (int i = 0; i < rows; i += step)
            {
                var part = Part(used, i, 0, Math.Min(step, rows - i), columns);
                object[,] v = Values(part), f = Formulas(part, false);
                for (int y = 0; y < v.GetLength(0); y++)
                    for (int x = 0; x < columns; x++)
                    {
                        if ("".Equals(v[y, x]) && "".Equals(f[y, x])) continue;
                        if (!wanted(v[y, x], Equals(f[y, x], v[y, x]) ? null : f[y, x] as string)) continue;
                        count++;
                        if (areas.Count < most) areas.Add(new object[] { used.Row - 1 + i + y, used.Column - 1 + x, 1, 1 });
                    }
            }
            return Found(count, areas);
        }

        /// <summary>The merged cells in a range: halves it until a part has none or is one of them.</summary>
        object Merged(Excel.Range r)
        {
            var s = r.Worksheet;
            var areas = new List<object>();
            var seen = new HashSet<string>();
            void Visit(int row, int column, int rows, int columns)
            {
                var part = Area(s, row, column, rows, columns);
                object some = part.MergeCells;
                if (some is bool any && !any) return;
                if (some is bool)
                {
                    var m = Area(s, row, column, 1, 1).MergeArea;
                    int mr = m.Row, mc = m.Column, mh = m.Rows.Count, mw = m.Columns.Count;
                    if (seen.Add(mr + ":" + mc)) areas.Add(new object[] { mr - 1, mc - 1, mh, mw });
                    if (mr + mh >= row + rows && mc + mw >= column + columns) return;
                }
                if (rows * (long)columns == 1) return;
                if (rows >= columns) { Visit(row, column, rows / 2, columns); Visit(row + rows / 2, column, rows - rows / 2, columns); }
                else { Visit(row, column, rows, columns / 2); Visit(row, column + columns / 2, rows, columns - columns / 2); }
            }
            var used = app.Intersect(r, s.UsedRange);
            if (used != null) Visit(used.Row, used.Column, used.Rows.Count, used.Columns.Count);
            return Found(areas.Count, areas);
        }

        // ---------- writing cells ----------
        /// <summary>One value for the whole range, or a block of rows. null leaves a cell as it is. A text that starts with = is a formula, one that starts with ' stays text.</summary>
        static void Fill(Excel.Range r, object content, bool r1c1)
        {
            if (!(content is object[] rows)) { One(r, Plain(content, r), r1c1); return; }
            int top = r.Row, left = r.Column, columns = rows.Length == 0 ? 0 : ((object[])rows[0]).Length;
            if (rows.Length != r.Rows.Count || columns != r.Columns.Count) throw new StepError("InvalidArgument", "The number of rows or columns does not match the range");
            var s = r.Worksheet;
            var cells = new object[rows.Length, columns];
            var big = new List<int[]>();
            bool quoted = false;
            for (int i = 0; i < rows.Length; i++)
            {
                var row = (object[])rows[i];
                if (row.Length != columns) throw new StepError("InvalidArgument", "The rows do not all have the same length");
                for (int j = 0; j < columns; j++)
                    if (row[j] is string text && text.Length > Longest) big.Add(new[] { i, j });
                    else quoted |= (cells[i, j] = row[j]) is string t && t.StartsWith("'", StringComparison.Ordinal);
            }
            if (quoted)
                foreach (object[] b in Blocks(r, x => x.NumberFormat))
                    if ("@".Equals(b[4]))
                        for (int i = (int)b[0]; i < (int)b[0] + (int)b[2]; i++) for (int j = (int)b[1]; j < (int)b[1] + (int)b[3]; j++) cells[i, j] = Plain(cells[i, j]);
            // Excel takes a table away when all of it is written at once, so its first row goes apart
            var cuts = new HashSet<int>();
            if (rows.Length > 1) foreach (Excel.ListObject t in s.ListObjects) cuts.Add(t.Range.Row + 1 - top);
            foreach (int[] b in Rectangles(cells, cuts))
            {
                var part = new object[b[2], b[3]];
                bool formulas = false;
                for (int i = 0; i < b[2]; i++)
                    for (int j = 0; j < b[3]; j++) formulas |= (part[i, j] = cells[b[0] + i, b[1] + j]) is string t && t.StartsWith("=", StringComparison.Ordinal);
                var to = Area(s, top + b[0], left + b[1], b[2], b[3]);
                if (!formulas) { to.Value2 = Grid(part, v => "".Equals(v) ? null : v); continue; }  // null: really empty
                try { SetFormula(to, part, r1c1); }
                catch (Exception e) when ((e is COMException || e is OutOfMemoryException) && !Bridge.IsBusy(e) && !s.ProtectContents)  // "out of memory" is what Excel says to a wrong formula in a block
                {
                    // Excel does not say which formula it refuses, so find out
                    for (int i = 0; i < b[2]; i++) for (int j = 0; j < b[3]; j++) One(Area(s, top + b[0] + i, left + b[1] + j, 1, 1), part[i, j], r1c1);
                }
            }
            foreach (int[] b in big)
            {
                var to = Area(s, top + b[0], left + b[1], 1, 1);
                One(to, Plain(((object[])rows[b[0]])[b[1]], to), r1c1);
            }
        }

        /// <summary>A cell with the format Text keeps every text as it is, so there the apostrophe in front would be one too many.</summary>
        static object Plain(object v) => v is string s && s.StartsWith("'", StringComparison.Ordinal) ? s.Substring(1) : v;
        static object Plain(object v, Excel.Range r) => "@".Equals((object)r.NumberFormat) ? Plain(v) : v;

        static void One(Excel.Range r, object v, bool r1c1)
        {
            if (!(v is string s && s.StartsWith("=", StringComparison.Ordinal))) { r.Value2 = v; return; }
            try { SetFormula(r, v, r1c1); }
            catch (COMException e) when (!Bridge.IsBusy(e) && !r.Worksheet.ProtectContents) { throw new StepError("InvalidFormula", "Excel does not accept the formula in " + Address(r) + ": " + (s.Length > 300 ? s.Substring(0, 300) + "…" : s)); }
        }

        /// <summary>The blocks of cells that hold something (not null), as row, column, rows, columns. A new block starts at the rows in cuts.</summary>
        static IEnumerable<int[]> Rectangles(object[,] cells, HashSet<int> cuts)
        {
            var done = new List<int[]>();
            var above = new List<int[]>();
            for (int i = 0; i < cells.GetLength(0); i++)
            {
                var here = new List<int[]>();
                if (cuts.Contains(i)) above.Clear();
                for (int j = 0; j < cells.GetLength(1); j++)
                {
                    if (cells[i, j] == null) continue;
                    int from = j;
                    while (j + 1 < cells.GetLength(1) && cells[i, j + 1] != null) j++;
                    var same = above.Find(b => b[1] == from && b[3] == j - from + 1);
                    if (same == null) done.Add(same = new[] { i, from, 0, j - from + 1 });
                    same[2]++;
                    here.Add(same);
                }
                above = here;
            }
            return done;
        }

        void Insert(Excel.Range r, bool right)
        {
            try { r.Insert(right ? Excel.XlInsertShiftDirection.xlShiftToRight : Excel.XlInsertShiftDirection.xlShiftDown, Skip); }
            catch (COMException e) when (!Bridge.IsBusy(e) && !r.Worksheet.ProtectContents) { throw new StepError("InsertDeleteConflict", e.Message); }
        }

        // ---------- how cells look ----------
        /// <summary>Splits a range into blocks that all look the same: [row, column, rows, columns, look].</summary>
        static List<object> Blocks(Excel.Range r, Func<Excel.Range, object> look)
        {
            var s = r.Worksheet;
            int top = r.Row, left = r.Column;
            var found = new List<object>();
            void Visit(int row, int column, int rows, int columns)
            {
                object v = look(Area(s, row, column, rows, columns));
                if (!Mixed(v) || rows == 1 && columns == 1) { found.Add(new[] { row - top, column - left, rows, columns, v }); return; }
                bool byRow = columns == 1 || rows > 1 && !Mixed(look(Area(s, row, column, 1, columns)));
                if (byRow) { Visit(row, column, rows / 2, columns); Visit(row + rows / 2, column, rows - rows / 2, columns); }
                else { Visit(row, column, rows, columns / 2); Visit(row, column + columns / 2, rows, columns - columns / 2); }
            }
            Visit(top, left, r.Rows.Count, r.Columns.Count);
            return found;
        }

        static readonly int[] Edges = { 7, 8, 9, 10 };  // left, top, bottom, right
        const int None = -4142;

        /// <summary>For more than one column, Hidden only tells about the first. Their width tells when they differ, and is 0 for a hidden one.</summary>
        static object Hidden(object size, object first) => Mixed(size) ? null : Num(size) == 0 ? true : first;

        static object Look(Excel.Range r, string what)
        {
            switch (what)
            {
                case "numberFormat": return r.NumberFormat;
                case "bold": return r.Font.Bold;
                case "italic": return r.Font.Italic;
                case "color":
                    object number = r.Font.Color;
                    if (Mixed(number)) return null;
                    try { return new object[] { r.Font.ThemeColor, r.Font.TintAndShade }; }  // also the usual black: put back as a number, it would stay black in a blue table header
                    catch (ArgumentException) { return number; }  // not a colour of the theme
                case "name": return r.Font.Name;
                case "size": return r.Font.Size;
                case "align": return r.HorizontalAlignment;
                case "wrap": return r.WrapText;
                case "columnWidth": return r.ColumnWidth;
                case "rowHeight": return r.RowHeight;
                case "rowHidden": return Hidden(r.RowHeight, r.EntireRow.Hidden);
                case "columnHidden": return Hidden(r.ColumnWidth, r.EntireColumn.Hidden);
                case "underline": object under = r.Font.Underline; return Mixed(under) ? null : (object)(Num(under) != None);
                case "strike": return r.Font.Strikethrough;
                case "valign": return r.VerticalAlignment;
                case "indent": return r.IndentLevel;
                case "fill":
                    object pattern = r.Interior.Pattern, color = r.Interior.Color;
                    if (Mixed(pattern)) return null;
                    if (Num(pattern) == None) return "none";
                    return Mixed(color) || Num(color) == 0 && Num((object)r.CountLarge) > 1 ? null : color;  // several colours: Excel says 0, the same as black
                case "borders":
                    int rows = r.Rows.Count, columns = r.Columns.Count;
                    if (rows * (long)columns == 1) return Edges.Select(i => { var b = r.Borders[(Excel.XlBordersIndex)i]; object line = b.LineStyle; return Mixed(line) || Num(line) == None ? null : new object[] { line, (object)b.Weight, (object)b.Color }; }).ToArray();
                    foreach (int i in Edges.Concat(columns > 1 ? new[] { 11 } : new int[0]).Concat(rows > 1 ? new[] { 12 } : new int[0]))
                    {
                        object line = r.Borders[(Excel.XlBordersIndex)i].LineStyle;
                        if (Mixed(line) || Num(line) != None) return null;
                    }
                    return "none";
            }
            throw new StepError("InvalidArgument", "Unknown: format " + what);
        }

        static void Look(Excel.Range r, string what, object v)
        {
            switch (what)
            {
                case "numberFormat": r.NumberFormat = v; return;
                case "bold": r.Font.Bold = v; return;
                case "italic": r.Font.Italic = v; return;
                case "color": if (v is object[] theme) { r.Font.ThemeColor = (int)Num(theme[0]); r.Font.TintAndShade = theme[1]; } else r.Font.Color = Colour(v); return;
                case "name": r.Font.Name = v; return;
                case "size": r.Font.Size = v; return;
                case "align": r.HorizontalAlignment = v is string side ? (side == "Left" ? -4131 : side == "Right" ? -4152 : side == "Center" ? -4108 : 1) : (int)Num(v); return;
                case "wrap": r.WrapText = v; return;
                case "columnWidth": if (v != null) r.ColumnWidth = v; return;
                case "rowHeight": if (v != null) r.RowHeight = v; return;
                case "rowHidden": if (v != null) r.EntireRow.Hidden = v; return;
                case "columnHidden": if (v != null) r.EntireColumn.Hidden = v; return;
                case "underline": r.Font.Underline = true.Equals(v) ? 2 : None; return;
                case "strike": r.Font.Strikethrough = v; return;
                case "valign": r.VerticalAlignment = v is string high ? (high == "Top" ? -4160 : high == "Center" ? -4108 : -4107) : (int)Num(v); return;
                case "indent": r.IndentLevel = v; return;
                case "fill": if ("none".Equals(v)) r.Interior.Pattern = None; else if (v != null) r.Interior.Color = Colour(v); return;
                case "borders":
                    var edges = (object[])v;
                    for (int i = 0; i < Edges.Length; i++)
                        if (edges[i] is object[] line)
                        {
                            var b = r.Borders[(Excel.XlBordersIndex)Edges[i]];
                            b.LineStyle = (int)Num(line[0]); b.Weight = (int)Num(line[1]); b.Color = (int)Num(line[2]);
                        }
                    return;
            }
            throw new StepError("InvalidArgument", "Unknown: format " + what);
        }

        /// <summary>Gives cells the looks back that looks.get returned.</summary>
        static void Restore(Excel.Range r, Dictionary<string, object> looks)
        {
            foreach (var look in looks)
            {
                if (look.Key == "borders") Border(r, "all", "None", null, null);  // two cells share the line between them, so all lines go first
                foreach (object[] b in (object[])look.Value) if (look.Key != "borders" || b[4] is object[]) Look(Part(r, b), look.Key, b[4]);
            }
        }

        static void Border(Excel.Range r, string edge, string style, string color, string weight)
        {
            if (edge == "all") { foreach (string e in new[] { "EdgeLeft", "EdgeTop", "EdgeBottom", "EdgeRight", "InsideVertical", "InsideHorizontal" }) Border(r, e, style, color, weight); return; }
            int i = edge == "EdgeLeft" ? 7 : edge == "EdgeTop" ? 8 : edge == "EdgeBottom" ? 9 : edge == "EdgeRight" ? 10 : edge == "InsideVertical" ? 11 : 12;
            if (i == 11 && r.Columns.Count == 1 || i == 12 && r.Rows.Count == 1) return;  // nothing inside
            var b = r.Borders[(Excel.XlBordersIndex)i];
            b.LineStyle = style == "None" ? None : style == "Double" ? -4119 : style == "Dotted" ? -4118 : 1;
            if (weight != null) b.Weight = weight == "Thick" ? 4 : weight == "Medium" ? -4138 : 2;
            if (color != null) b.Color = Colour(color);
        }

        /// <summary>'#1F4E79' or a name such as 'red', for Excel, which keeps blue first.</summary>
        static int Colour(object v)
        {
            if (!(v is string s)) return (int)Num(v);
            if (Regex.IsMatch(s, "^[0-9A-Fa-f]{6}$")) s = "#" + s;
            var c = default(System.Drawing.Color);
            try { c = System.Drawing.ColorTranslator.FromHtml(s); } catch (Exception) { }  // .NET has no plain "is this a colour"
            if (c.A == 0) throw new StepError("InvalidArgument", "“" + s + "” is not a colour. Use a code such as #1F4E79");
            return c.R | c.G << 8 | c.B << 16;
        }

        // ---------- tables ----------
        IEnumerable<Excel.ListObject> Tables(object on)
        {
            var sheets = on == null ? book.Worksheets.Cast<Excel.Worksheet>() : new[] { on as Excel.Worksheet ?? ((Excel.Range)on).Worksheet };
            return sheets.SelectMany(s => s.ListObjects.Cast<Excel.ListObject>()).Where(t => !(on is Excel.Range r) || app.Intersect(t.Range, r) != null);
        }

        Excel.ListObject Table(string name, bool orNull) => Tables(null).FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.CurrentCultureIgnoreCase))
            ?? (orNull ? null : throw new StepError("ItemNotFound", "There is no table named " + name));

        /// <summary>The rows. An empty table still shows one blank row, and that is where the first row goes.</summary>
        static Excel.Range Body(Excel.ListObject t)
        {
            if (t.DataBodyRange != null) return t.DataBodyRange;
            return t.InsertRowRange ?? Part(t.HeaderRowRange, 1, 0, 1, t.HeaderRowRange.Columns.Count);
        }

        static Excel.ListColumn Column(Excel.ListObject t, object which)  // a name, or a place from 0
        {
            if (which is double n) return t.ListColumns[(int)n + 1];
            foreach (Excel.ListColumn c in t.ListColumns) if (string.Equals(c.Name, (string)which, StringComparison.CurrentCultureIgnoreCase)) return c;
            throw new StepError("ItemNotFound", "Table " + t.Name + " has no column named " + which);
        }

        object TableGet(Excel.ListObject t, string p)
        {
            switch (p)
            {
                case "mark": var m = Key.Match(t.Comment ?? ""); return m.Success ? m.Groups[1].Value : null;  // stays when the user renames the table
                case "name": return t.Name;
                case "showHeaders": return t.ShowHeaders;
                case "showTotals": return t.ShowTotals;
                case "isDataFiltered": return t.AutoFilter != null && t.AutoFilter.FilterMode;
                case "criteria": return Criteria(t);
                case "style": object style = t.TableStyle; return style is Excel.TableStyle known ? known.Name : style as string ?? "";
            }
            throw new StepError("InvalidArgument", "Unknown: table " + p);
        }

        static void TableSet(Excel.ListObject t, string p, object v)
        {
            switch (p)
            {
                case "name": t.Name = (string)v; return;
                case "showTotals": t.ShowTotals = (bool)v; return;
                case "style": t.TableStyle = v; return;
                case "mark": string now = t.Comment ?? "", mark = "Claude x Databricks " + v; t.Comment = Key.IsMatch(now) ? Key.Replace(now, mark) : (now + " " + mark).Trim(); return;
            }
            throw new StepError("InvalidArgument", "Unknown: table " + p);
        }

        /// <summary>The filter of every column, or null, to put it back later. Some (colours, dates picked in the list) cannot be read: those are empty.</summary>
        static object Criteria(Excel.ListObject t)
        {
            var all = new List<object>();
            if (t.AutoFilter != null)
                foreach (Excel.Filter f in t.AutoFilter.Filters)
                {
                    if (!f.On) { all.Add(null); continue; }
                    var c = new Dictionary<string, object>();
                    try
                    {
                        c["operator"] = (int)f.Operator;
                        object one = f.Criteria1;
                        if (one is Array || one is string || one is double || one is int) c[one is Array ? "values" : "criterion1"] = one;  // not a colour or an icon
                        if (f.Operator == Excel.XlAutoFilterOperator.xlAnd || f.Operator == Excel.XlAutoFilterOperator.xlOr) c["criterion2"] = (object)f.Criteria2;
                    }
                    catch (COMException e) when (!Bridge.IsBusy(e)) { }
                    all.Add(c);
                }
            return all;
        }

        static void Filter(Excel.Range r, int column, Dictionary<string, object> c)
        {
            c.TryGetValue("operator", out object how); c.TryGetValue("values", out object values); c.TryGetValue("criterion1", out object one); c.TryGetValue("criterion2", out object two);
            if (values == null && one == null) throw new StepError("InvalidArgument", "This filter cannot be put back");
            var op = values != null ? Excel.XlAutoFilterOperator.xlFilterValues : how == null || Num(how) == 0 ? Excel.XlAutoFilterOperator.xlAnd : (Excel.XlAutoFilterOperator)(int)Num(how);
            r.AutoFilter(column, values != null ? ((object[])values).Select(v => (object)Say(v)).ToArray() : one is double d ? (int)d : one, op, two ?? Skip, Skip);
        }

        // ---------- charts ----------
        static readonly Dictionary<string, int> Kinds = new Dictionary<string, int>
        {
            ["ColumnClustered"] = 51, ["ColumnStacked"] = 52, ["ColumnStacked100"] = 53, ["BarClustered"] = 57, ["BarStacked"] = 58, ["BarStacked100"] = 59, ["Line"] = 4, ["LineStacked"] = 63,
            ["LineMarkers"] = 65, ["Pie"] = 5, ["Doughnut"] = -4120, ["Area"] = 1, ["AreaStacked"] = 76, ["AreaStacked100"] = 77, ["XYScatter"] = -4169, ["XYScatterLines"] = 74,
            ["XYScatterSmooth"] = 72, ["Bubble"] = 15, ["Radar"] = -4151, ["Treemap"] = 117, ["Histogram"] = 118, ["Waterfall"] = 119, ["Sunburst"] = 120, ["BoxWhisker"] = 121, ["Pareto"] = 122, ["Funnel"] = 123,
        };
        static Excel.XlChartType Kind(string name) => Kinds.TryGetValue(name, out int n) ? (Excel.XlChartType)n : throw new StepError("InvalidArgument", "Unknown chart type: " + name);
        static object PlotBy(string by) => by == "Rows" ? 1 : by == "Columns" ? 2 : Skip;

        static Excel.ChartObject Chart(Excel.Worksheet s, string name, bool orNull)
        {
            foreach (Excel.ChartObject c in (Excel.ChartObjects)(object)s.ChartObjects(Skip)) if (string.Equals(c.Name, name, StringComparison.CurrentCultureIgnoreCase)) return c;
            return orNull ? null : throw new StepError("ItemNotFound", "There is no chart named " + name);
        }

        static object AddChart(Excel.Worksheet s, string type, Excel.Range source, string by)
        {
            bool here = source.Worksheet.Name == s.Name;  // next to its data
            double left = here ? Num((object)source.Left) + Num((object)source.Width) + 20 : 20, top = here ? Num((object)source.Top) : 20;
            var chart = s.Shapes.AddChart2(-1, (int)Kind(type), left, top, 480, 288, true).Chart;
            chart.SetSourceData(source, PlotBy(by));
            return chart.Parent;
        }

        static object ChartGet(object o, string p)
        {
            var c = o as Excel.ChartObject;
            switch (p)
            {
                case "name": return c != null ? c.Name : ((Excel.Chart)o).Name;
                case "chartType":
                    try { int n = (int)c.Chart.ChartType; return Kinds.FirstOrDefault(k => k.Value == n).Key ?? ""; }
                    catch (COMException e) when (!Bridge.IsBusy(e)) { return ""; }  // a chart of several types
            }
            throw new StepError("InvalidArgument", "Unknown: chart " + p);
        }

        static Excel.Axis Axis(Excel.Chart c, Excel.XlAxisType which = Excel.XlAxisType.xlValue) => (Excel.Axis)(object)c.Axes((int)which, Excel.XlAxisGroup.xlPrimary);
        static void Title(Excel.Axis x, string text) { x.HasTitle = text != ""; if (text != "") x.AxisTitle.Text = text; }

        static void ChartSet(Excel.ChartObject o, string p, object v)
        {
            var c = o.Chart;
            switch (p)
            {
                case "name": o.Name = (string)v; return;
                case "chartType": c.ChartType = Kind((string)v); return;
                case "title": c.HasTitle = true; c.ChartTitle.Text = (string)v; return;
                case "titleSize": c.ChartTitle.Font.Size = v; return;
                case "titleBold": c.ChartTitle.Font.Bold = v; return;
                case "legend": c.HasLegend = (bool)v; return;
                case "legendPosition": c.HasLegend = true; c.Legend.Position = (string)v == "Top" ? Excel.XlLegendPosition.xlLegendPositionTop : (string)v == "Right" ? Excel.XlLegendPosition.xlLegendPositionRight : Excel.XlLegendPosition.xlLegendPositionBottom; return;
                case "gridlines": Axis(c).HasMajorGridlines = (bool)v; return;
                case "axisMin": if (v == null) Axis(c).MinimumScaleIsAuto = true; else Axis(c).MinimumScale = Num(v); return;
                case "axisMax": if (v == null) Axis(c).MaximumScaleIsAuto = true; else Axis(c).MaximumScale = Num(v); return;
                case "valueTitle": Title(Axis(c), (string)v); return;
                case "categoryTitle": Title(Axis(c, Excel.XlAxisType.xlCategory), (string)v); return;
                case "axisFormat": Axis(c).TickLabels.NumberFormat = (string)v; return;
                case "gapWidth":
                    var groups = (Excel.ChartGroups)(object)c.ChartGroups(Skip);
                    for (int i = 1; i <= groups.Count; i++) try { groups.Item(i).GapWidth = (int)Num(v); } catch (COMException e) when (!Bridge.IsBusy(e)) { }  // only columns and bars have one
                    return;
            }
            throw new StepError("InvalidArgument", "Unknown: chart " + p);
        }

        static IEnumerable<Excel.Series> Series(Excel.Chart c)
        {
            var all = (Excel.SeriesCollection)(object)c.SeriesCollection(Skip);
            for (int i = 1; i <= all.Count; i++) yield return all.Item(i);
        }

        static void SeriesSet(Excel.Series s, string p, object v)
        {
            switch (p)
            {
                case "chartType": s.ChartType = Kind((string)v); return;
                case "axisGroup": s.AxisGroup = (string)v == "Secondary" ? Excel.XlAxisGroup.xlSecondary : Excel.XlAxisGroup.xlPrimary; return;
                case "name": s.Name = (string)v; return;
                case "line": s.Format.Line.Visible = Office.MsoTriState.msoTrue; s.Format.Line.ForeColor.RGB = Colour(v); return;
                case "fill": s.Format.Fill.Visible = Office.MsoTriState.msoTrue; s.Format.Fill.Solid(); s.Format.Fill.ForeColor.RGB = Colour(v); return;
                case "trendline": var trends = (Excel.Trendlines)(object)s.Trendlines(Skip); if (!(bool)v) while (trends.Count > 0) trends.Item(1).Delete(); else if (trends.Count == 0) trends.Add(Excel.XlTrendlineType.xlLinear, Skip, Skip, Skip, Skip, Skip, Skip, Skip, Skip); return;
                case "labels": s.HasDataLabels = (bool)v; return;
                case "labelFormat": ((Excel.DataLabels)(object)s.DataLabels(Skip)).NumberFormat = (string)v; return;
            }
            throw new StepError("InvalidArgument", "Unknown: series " + p);
        }

        /// <summary>From the top left of one cell to the bottom right of another. Without the second one only the place changes.</summary>
        static void Place(Excel.ChartObject c, string from, string to)
        {
            var s = (Excel.Worksheet)(object)c.Parent;
            var a = Range(s, from);
            c.Left = Num((object)a.Left); c.Top = Num((object)a.Top);
            if (to == null) return;
            var b = Range(s, to);
            c.Width = Num((object)b.Left) + Num((object)b.Width) - c.Left; c.Height = Num((object)b.Top) + Num((object)b.Height) - c.Top;
        }

        // ---------- large loads ----------
        /// <summary>
        /// While the selected cell is inside a table, Excel needs 20 times longer to write on that sheet. So the selection moves
        /// to the last cell of the sheet for as long as that takes. Returns what puts it back, or null when nothing was moved.
        /// </summary>
        public Action Park()
        {
            try
            {
                var cell = window.ActiveCell;
                if (app.ActiveWindow.Hwnd != window.Hwnd || !((object)window.Selection is Excel.Range selected) || cell == null || cell.ListObject == null) return null;
                int row = window.ScrollRow, column = window.ScrollColumn;
                var s = cell.Worksheet;
                Quietly(() => Area(s, s.Rows.Count, s.Columns.Count, 1, 1).Select());
                return () => Quietly(() => { selected.Select(); cell.Activate(); window.ScrollRow = row; window.ScrollColumn = column; });
            }
            catch (COMException) { return null; }  // it is only slower
        }
    }
}

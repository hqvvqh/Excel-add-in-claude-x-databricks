using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

/* A made-up Excel for tests: one workbook in memory, behind the interfaces of the real one. It knows only what Steps.cs uses
   and does what Excel is known to do; it does not prove that real Excel behaves the same. */
namespace ClaudeXDatabricks
{
    /// <summary>Gives a plain class the shape of an Excel interface. Members are found by their name.</summary>
    public class Duck : DispatchProxy
    {
        internal Fake It;
        internal static object Wrap(object o)
        {
            if (!(o is Fake f)) return o;
            if (f.Face == null) { f.Face = Create(f.Kind, typeof(Duck)); ((Duck)f.Face).It = f; }
            return f.Face;
        }
        internal static object Bare(object o) => o is Duck d ? d.It : o == Type.Missing ? null : o;
        protected override object Invoke(MethodInfo m, object[] args) => It.Call(m.Name, m.ReturnType, args);
    }

    abstract class Fake
    {
        public object Face;
        public abstract Type Kind { get; }
        public static COMException Refuse(string why = "Exception from HRESULT: 0x800A03EC") => new COMException(why, unchecked((int)0x800A03EC));

        public virtual object Call(string name, Type returns, object[] args)
        {
            var m = GetType().GetMethod(name == "get__Default" ? "get_Item" : name) ?? throw new NotImplementedException("The made-up Excel has no " + GetType().Name + "." + name);
            try { return Duck.Wrap(m.Invoke(this, args.Take(m.GetParameters().Length).Select(Duck.Bare).ToArray())); }
            catch (TargetInvocationException e) { ExceptionDispatchInfo.Throw(e.InnerException); throw; }
        }
    }

    /// <summary>Takes everything that is set and gives it back, for charts.</summary>
    sealed class FAny : Fake
    {
        static readonly Dictionary<string, Type> Known = new Dictionary<string, Type> { ["Axes"] = typeof(Excel.Axis), ["DataLabels"] = typeof(Excel.DataLabels), ["ChartGroups"] = typeof(Excel.ChartGroups), ["ChartObjects"] = typeof(Excel.ChartObjects) };
        readonly Type kind;
        public readonly Dictionary<string, object> Has = new Dictionary<string, object>();
        public Action OnDelete;
        public FAny(Type kind) { this.kind = kind; }
        public override Type Kind => kind;
        public override object Call(string name, Type returns, object[] args)
        {
            if (name == "Delete") { OnDelete(); return null; }
            if (name == "Copy") { FSlides.Clipboard = "chart"; return null; }
            if (name.StartsWith("set_")) { Has[name.Substring(4)] = Duck.Bare(args[0]); return null; }
            name = name.Replace("get_", "");
            if (name == "SetSourceData") { Has["Source"] = ((FRange)Duck.Bare(args[0])).get_Address(false, false); return null; }
            if (Known.TryGetValue(name, out Type known)) returns = known;
            if (!Has.TryGetValue(name, out object v) && returns.IsInterface) Has[name] = v = new FAny(returns);
            return v is null && returns.IsValueType && returns != typeof(void) ? Activator.CreateInstance(returns) : Duck.Wrap(v);
        }
    }

    class FList : Fake
    {
        readonly Type kind;
        public readonly List<Fake> Items;
        public FList(Type kind, IEnumerable<Fake> items) { this.kind = kind; Items = items.ToList(); }
        public override Type Kind => kind;
        public int Count => Items.Count;
        public object Item(object i) => get_Item(i);
        public object get_Item(object i) => Items[Convert.ToInt32(i) - 1];
        public IEnumerator GetEnumerator() => Items.Select(Duck.Wrap).ToList().GetEnumerator();
    }

    // ---------- program, window, workbook ----------
    sealed class FApp : Fake
    {
        public override Type Kind => typeof(Excel.Application);
        public readonly FBook Book;
        public int Busy = -1;
        public Action Selected;  // the event
        public FApp() { Book = new FBook(this); }
        public Excel.XlCalculation Calculation { get; set; } = Excel.XlCalculation.xlCalculationAutomatic;
        public bool ScreenUpdating { get; set; } = true;
        public bool DisplayAlerts { get; set; } = true;
        public bool EnableEvents { get; set; } = true;
        public object CutCopyMode { set { } }
        public double MaxChange { get; set; } = .001;
        public int MaxIterations { get; set; } = 100;
        public FWindow ActiveWindow => Book.Window;
        public FList Windows => new FList(typeof(Excel.Windows), new[] { Book.Window });
        public FCount WorksheetFunction => new FCount();
        public object get_International(object i) => Convert.ToInt32(i) == (int)Excel.XlApplicationInternational.xlDecimalSeparator ? "." : ",";
        public void Goto(object r, object scroll) { var x = (FRange)r; x.Worksheet.Activate(); x.Select(); }
        public FRange Intersect(FRange a, FRange b)
        {
            if (a.Worksheet != b.Worksheet) throw Refuse();
            int r = Math.Max(a.Row, b.Row), c = Math.Max(a.Column, b.Column), r2 = Math.Min(a.Row + a.A[2], b.Row + b.A[2]), c2 = Math.Min(a.Column + a.A[3], b.Column + b.A[3]);
            return r2 > r && c2 > c ? new FRange(a.Worksheet, r, c, r2 - r, c2 - c) : null;
        }
    }

    sealed class FCount : Fake
    {
        public override Type Kind => typeof(Excel.WorksheetFunction);
        public double CountA(object r) => ((FRange)r).Cells_().Count(x => x.V != null || x.F != null);
    }

    sealed class FWindow : Fake
    {
        public const int Number = 7;
        public override Type Kind => typeof(Excel.Window);
        readonly FBook book;
        public FWindow(FBook book) { this.book = book; }
        public int Hwnd => Number;
        public object Parent => book;
        public object ActiveSheet => book.ActiveSheet;
        public FRange ActiveCell { get; set; }
        public object Selection { get; set; }
        public bool FreezePanes { get; set; }
        public int ScrollRow { get; set; } = 1;
        public int ScrollColumn { get; set; } = 1;
        public int SplitRow { get; set; }
        public int SplitColumn { get; set; }
        public void Activate() { }
    }

    sealed class FBook : Fake
    {
        public override Type Kind => typeof(Excel.Workbook);
        public readonly FApp App;
        public readonly FWindow Window;
        public readonly List<FSheet> All = new List<FSheet>();
        public readonly List<Fake> Parts = new List<Fake>();
        public FBook(FApp app)
        {
            App = app; Window = new FWindow(this);
            foreach (string n in new[] { "Data", "Report" }) All.Add(new FSheet(this) { Name = n });
            ActiveSheet = All[0];
            Window.Selection = new FRange(All[0], 1, 1, 3, 3); Window.ActiveCell = new FRange(All[0], 1, 1, 1, 1);
        }
        public string Name { get; set; } = "Sales pack Nov-26.xlsx";
        public string FullName => "C:\\Work\\" + Name;
        public bool ProtectStructure { get; set; }
        public bool Saved { get; set; }
        public FSheet ActiveSheet { get; set; }
        public Fake ActiveChart => null;
        public FSheets Worksheets => new FSheets(this);
        public FSheets Sheets => new FSheets(this);
        public FList Names => new FList(typeof(Excel.Names), new Fake[0]);
        public FParts CustomXMLParts => new FParts(this);
    }

    sealed class FParts : FList
    {
        readonly FBook book;
        readonly string text;
        public FParts(FBook book, string text = "") : base(typeof(Office.CustomXMLParts), new Fake[0]) { this.book = book; this.text = text; }
        public override object Call(string name, Type returns, object[] args)  // as in Excel, a list also holds the parts that were added after it was asked for
        {
            Items.Clear(); Items.AddRange(book.Parts.Where(p => ((FPart)p).XML.Contains(text)));
            return base.Call(name, returns, args);
        }
        public FParts SelectByNamespace(string ns) => new FParts(book, "xmlns=\"" + ns + "\"");
        public FPart Add(string xml, object schemas) { var p = new FPart(book) { XML = xml }; book.Parts.Add(p); return p; }
    }

    sealed class FPart : Fake
    {
        public override Type Kind => typeof(Office.CustomXMLPart);
        readonly FBook book;
        public FPart(FBook book) { this.book = book; }
        public string XML { get; set; }
        public void Delete() => book.Parts.Remove(this);
    }

    sealed class FSheets : FList
    {
        readonly FBook book;
        public FSheets(FBook book) : base(typeof(Excel.Sheets), book.All) { this.book = book; }
        public object Add(object before, object after)
        {
            if (book.ProtectStructure) throw Refuse("Workbook is protected and cannot be changed.");
            int i = 1; while (book.All.Any(s => s.Name == "Sheet" + i)) i++;
            var n = new FSheet(book) { Name = "Sheet" + i };
            book.All.Insert(book.All.IndexOf((FSheet)after) + 1, n);
            return book.ActiveSheet = n;
        }
    }

    // ---------- sheet ----------
    sealed class Cell
    {
        public string F; public object V;  // a formula, or a plain value
        public readonly Dictionary<string, object> Looks = new Dictionary<string, object>();
    }

    sealed class FSheet : Fake
    {
        public override Type Kind => typeof(Excel.Worksheet);
        public readonly FBook Book;
        public readonly SortedDictionary<(int R, int C), Cell> Map = new SortedDictionary<(int, int), Cell>();
        public readonly List<FTable> Tables = new List<FTable>();
        public readonly List<int[]> Merged = new List<int[]>();
        public readonly List<Fake> Charts = new List<Fake>();
        public readonly Dictionary<int, double> Widths = new Dictionary<int, double>();
        public readonly Dictionary<(int, int, bool), Dictionary<string, object>> Lines = new Dictionary<(int, int, bool), Dictionary<string, object>>();
        string name;
        public FSheet(FBook book) { Book = book; }
        public string Name
        {
            get => name;
            set
            {
                if (value.Length == 0 || value.Length > 31 || Regex.IsMatch(value, @"[\\/?*\[\]:]")) throw Refuse("You typed an invalid name for a sheet or chart.");
                if (Book.All.Any(s => s != this && s.name.Equals(value, StringComparison.OrdinalIgnoreCase))) throw Refuse("That name is already taken. Try a different one.");
                name = value;
            }
        }
        public Excel.XlSheetVisibility Visible { get; set; } = Excel.XlSheetVisibility.xlSheetVisible;
        public bool ProtectContents { get; set; }
        public bool AutoFilterMode => false;  // filters, pivot tables and shapes are only on the real Excel, see addin/test-excel
        public object PivotTables(object i) => new FList(typeof(Excel.PivotTables), new Fake[0]);
        public void Protect() => ProtectContents = true;
        public void Unprotect() => ProtectContents = false;
        public void Activate() => Book.ActiveSheet = this;
        public void Delete() { Book.All.Remove(this); if (Book.ActiveSheet == this) Book.ActiveSheet = Book.All[0]; }
        public FRange Cells => new FRange(this, 1, 1, 1048576, 16384);
        public FRange Rows => Cells.Rows;
        public FRange Columns => Cells.Columns;
        public FTables ListObjects => new FTables(this);
        public object ChartObjects(object i) => new FList(typeof(Excel.ChartObjects), Charts);
        public FShapes Shapes => new FShapes(this);
        public FRange UsedRange => Map.Count + Merged.Count == 0 ? new FRange(this, 1, 1, 1, 1) : Box(Map.Keys.Concat(Merged.SelectMany(m => new[] { (m[0], m[1]), (m[0] + m[2] - 1, m[1] + m[3] - 1) })));
        FRange Box(IEnumerable<(int R, int C)> k) { int r = k.Min(x => x.R), c = k.Min(x => x.C); return new FRange(this, r, c, k.Max(x => x.R) - r + 1, k.Max(x => x.C) - c + 1); }

        public FRange get_Range(object a, object b)
        {
            if (a is FRange x && b is FRange y) return new FRange(this, x.Row, x.Column, y.Row - x.Row + 1, y.Column - x.Column + 1);
            var m = Regex.Match(((string)a).Replace("$", ""), @"^([A-Za-z]{1,3})?(\d+)?(?::([A-Za-z]{1,3})?(\d+)?)?$");
            if (!m.Success || (string)a == "") throw Refuse();
            bool two = ((string)a).Contains(":"); if (!two && !(m.Groups[1].Success && m.Groups[2].Success)) throw Refuse();
            int c1 = m.Groups[1].Success ? A1.Number(m.Groups[1].Value) : 1, r1 = m.Groups[2].Success ? int.Parse(m.Groups[2].Value) : 1;
            int c2 = m.Groups[3].Success ? A1.Number(m.Groups[3].Value) : two ? 16384 : c1, r2 = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : two ? 1048576 : r1;
            return new FRange(this, Math.Min(r1, r2), Math.Min(c1, c2), Math.Abs(r2 - r1) + 1, Math.Abs(c2 - c1) + 1);
        }

        /// <summary>Every change goes through here.</summary>
        public void Free()
        {
            if (ProtectContents) throw Refuse("The cell or chart you're trying to change is on a protected sheet.");
            if (Book.App.Busy >= 0 && Book.App.Busy-- == 0) throw new COMException("Exception from HRESULT: 0x800AC472", unchecked((int)0x800AC472));
        }
        public Cell At(int r, int c) { if (!Map.TryGetValue((r, c), out var x)) Map[(r, c)] = x = new Cell(); return x; }

        public void Put(int r, int c, object v, bool r1c1)
        {
            var x = At(r, c);
            x.F = null; x.V = null;
            if (v is null || "".Equals(v)) { if (x.Looks.Count == 0) Map.Remove((r, c)); return; }
            if (!(v is string t)) { x.V = v is bool ? v : Convert.ToDouble(v); return; }
            if (x.Looks.TryGetValue("NumberFormat", out object f) && "@".Equals(f)) x.V = t;  // also an apostrophe
            else if (t[0] == '\'') x.V = t.Substring(1);
            else if (t[0] == '=')
            {
                if (t.Count(y => y == '(') != t.Count(y => y == ')')) { Map.Remove((r, c)); throw Refuse(); }
                x.F = r1c1 ? A1.FromR1C1(t, r, c) : t;
            }
            else x.V = double.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out double d) ? d : Regex.IsMatch(t, @"^(\d{1,4}[-/]\d{1,2}([-/]\d{1,4})?|[A-Za-z]{3}-?\d+)$") ? 46000.0 : (object)t;  // as if typed: looks like a number or a date
        }

        public object CircularReference => null;
        /// <summary>Only formulas that Value() knows; also with cells of another sheet.</summary>
        public object Evaluate(object formula)
        {
            string f = Regex.Replace((string)formula, @"(?:'((?:[^']|'')+)'|(\w+))!([A-Z]+)(\d+)", m => Convert.ToString(Book.All.First(s => s.Name == m.Groups[1].Value.Replace("''", "'") + m.Groups[2].Value).Value(int.Parse(m.Groups[4].Value), A1.Number(m.Groups[3].Value)), CultureInfo.InvariantCulture));
            Map[(1048576, 16384)] = new Cell { F = f };
            try { return Value(1048576, 16384); } finally { Map.Remove((1048576, 16384)); }
        }

        static int Error(int n) => unchecked((int)0x800A0000 | n);
        public object Value(int r, int c, int depth = 0)
        {
            if (!Map.TryGetValue((r, c), out var x)) return null;
            if (x.F == null) return x.V;
            if (depth > 20) return Error(2023);
            try
            {
                double Num(int a, int b) => Value(a, b, depth + 1) is double d ? d : 0;
                string e = Regex.Replace(x.F.Substring(1), @"(SUM|SUBTOTAL)\((?:(\d+),)?(\w*)\[([^\]]+)\]\)", m =>  // =SUM(Table[Column]), and =SUBTOTAL(109,[Column]) inside the table
                {
                    var t = Book.All.SelectMany(y => y.Tables).First(y => m.Groups[3].Value == "" ? y.S == this && y.Range.Holds(r, c) : y.Name == m.Groups[3].Value);
                    var b = t.DataBodyRange; int at = Enumerable.Range(t.A[1], t.A[3]).First(y => m.Groups[4].Value.Equals(t.S.Value(t.A[0], y)));
                    var all = Enumerable.Range(b.Row, b.A[2]).Select(y => t.S.Value(y, at, depth + 1)).ToList();
                    return (m.Groups[2].Value == "103" ? all.Count(y => y != null) : all.OfType<double>().Sum()).ToString("0.0###########", CultureInfo.InvariantCulture);
                });
                e = Regex.Replace(e, @"\b([A-Z]{1,3})(\d+)\b", m => "(" + Num(int.Parse(m.Groups[2].Value), A1.Number(m.Groups[1].Value)).ToString("0.0###########", CultureInfo.InvariantCulture) + ")");
                double v = Convert.ToDouble(new DataTable { Locale = CultureInfo.InvariantCulture }.Compute(e, null));
                return double.IsFinite(v) ? (object)v : Error(2007);
            }
            catch (DivideByZeroException) { return Error(2007); }
            catch (InvalidExpressionException) { return Error(2029); }
            catch (InvalidOperationException) { return Error(2023); }  // no such table or column
        }
    }

    static class A1
    {
        public static int Number(string letters) => letters.ToUpperInvariant().Aggregate(0, (n, ch) => n * 26 + ch - 'A' + 1);
        public static string Letters(int n) { string s = ""; for (; n > 0; n = (n - 1) / 26) s = (char)('A' + (n - 1) % 26) + s; return s; }
        static string Off(int n) => n == 0 ? "" : "[" + n + "]";
        static int Int(Group g) => g.Success ? int.Parse(g.Value) : 0;
        public static string ToR1C1(string f, int r, int c) => Regex.Replace(f, @"\b([A-Z]{1,3})(\d+)\b", m => "R" + Off(int.Parse(m.Groups[2].Value) - r) + "C" + Off(Number(m.Groups[1].Value) - c));
        public static string FromR1C1(string f, int r, int c) => Regex.Replace(f, @"\bR(?:\[(-?\d+)\])?C(?:\[(-?\d+)\])?(?![A-Za-z(])", m => Letters(c + Int(m.Groups[2])) + (r + Int(m.Groups[1])));
    }

    // ---------- range ----------
    sealed class FRange : Fake
    {
        public override Type Kind => typeof(Excel.Range);
        readonly FSheet s;
        readonly int[][] all;  // areas: row, column, rows, columns
        readonly char by;
        public int[] A => all[0];
        public FRange(FSheet s, int row, int column, int rows, int columns) : this(s, new[] { new[] { row, column, rows, columns } }) { }
        public FRange(FSheet s, int[][] areas, char by = ' ')
        {
            this.s = s; all = areas; this.by = by;
            if (A[0] < 1 || A[1] < 1 || A[2] < 1 || A[3] < 1 || A[0] + A[2] > 1048577 || A[1] + A[3] > 16385) throw Refuse();
        }
        public FSheet Worksheet => s;
        public int Row => A[0];
        public int Column => A[1];
        public FRange Rows => new FRange(s, all, 'r');
        public FRange Columns => new FRange(s, all, 'c');
        public int Count => by == 'r' ? A[2] : by == 'c' ? A[3] : checked(A[2] * A[3]);
        public object CountLarge => all.Sum(x => (double)x[2] * x[3]);
        public FList Areas => new FList(typeof(Excel.Areas), all.Select(x => new FRange(s, new[] { x })));
        public object get_Item(object row, object column) => new FRange(s, A[0] + Convert.ToInt32(row) - 1, A[1] + Convert.ToInt32(column) - 1, 1, 1);
        public string get_Address(object a, object b) => A1.Letters(A[1]) + A[0] + (A[2] * (long)A[3] > 1 ? ":" + A1.Letters(A[1] + A[3] - 1) + (A[0] + A[2] - 1) : "");
        public FRange EntireColumn => new FRange(s, 1, A[1], 1048576, A[3]);
        public object Left => A[1] * 50.0;
        public object Top => A[0] * 15.0;
        public object Width => A[3] * 50.0;
        public object Height => A[2] * 15.0;

        IEnumerable<(int R, int C)> Places() { for (int i = 0; i < A[2]; i++) for (int j = 0; j < A[3]; j++) yield return (A[0] + i, A[1] + j); }
        public IEnumerable<Cell> Cells_() => s.Map.Where(x => Holds(x.Key.R, x.Key.C)).Select(x => x.Value);
        public bool Holds(int r, int c) => r >= A[0] && r < A[0] + A[2] && c >= A[1] && c < A[1] + A[3];
        bool IsOne => A[2] == 1 && A[3] == 1;

        // content
        object Read(Func<int, int, object> f)
        {
            if (IsOne) return f(A[0], A[1]);
            var g = Array.CreateInstance(typeof(object), new[] { A[2], A[3] }, new[] { 1, 1 });
            foreach (var (r, c) in Places()) g.SetValue(f(r, c), r - A[0] + 1, c - A[1] + 1);
            return g;
        }
        void Write(object v, bool r1c1)
        {
            s.Free();
            if (!(v is object[,] g)) { foreach (var (r, c) in Places().ToList()) s.Put(r, c, v, r1c1); return; }
            if (g.GetLength(0) != A[2] || g.GetLength(1) != A[3]) throw new InvalidOperationException("Excel would write #N/A here");
            if (g.Cast<object>().Any(x => x is string t && t.Length > 8203)) throw Refuse();
            try { foreach (var (r, c) in Places()) s.Put(r, c, g[r - A[0], c - A[1]], r1c1); }
            catch (COMException) when (!IsOne) { throw new OutOfMemoryException(); }  // what Excel says to a wrong formula in a block
        }
        object F(int r, int c, bool r1c1) => s.Map.TryGetValue((r, c), out var x) && x.F != null ? r1c1 ? A1.ToR1C1(x.F, r, c) : x.F : s.Value(r, c) ?? "";
        public object Copy(object to) { FSlides.Clipboard = "table"; return true; }
        /// <summary>Goal Seek, along the line through the last two tries. As in Excel it stops as soon as the difference is below MaxChange.</summary>
        public bool GoalSeek(object goal, object cell)
        {
            var input = (FRange)cell; double want = Convert.ToDouble(goal), a = input.Value2 == null ? 0 : Convert.ToDouble(input.Value2), b = a == 0 ? 1 : a * 1.01;
            double? F(double x) { input.Value2 = x; return Value2 as double?; }
            double? fa = F(a), fb = F(b);
            for (int n = 0; n < s.Book.App.MaxIterations && fa != null && fb != null && fb != fa && Math.Abs(fb.Value - want) > s.Book.App.MaxChange; n++)
            {
                double c = b - (fb.Value - want) * (b - a) / (fb.Value - fa.Value);
                a = b; fa = fb; b = c; fb = F(b);
            }
            return fb != null && Math.Abs(fb.Value - want) <= s.Book.App.MaxChange;
        }
        public object Value2 { get => Read((r, c) => s.Value(r, c)); set => Write(value, false); }
        public object Formula2 { get => Read((r, c) => F(r, c, false)); set => Write(value, false); }
        public object Formula2R1C1 { get => Read((r, c) => F(r, c, true)); set => Write(value, true); }
        public object HasSpill => false;
        public object Text => Convert.ToString(s.Value(A[0], A[1]), CultureInfo.InvariantCulture);
        public object HasFormula { get { int n = Cells_().Count(x => x.F != null); return n == 0 ? false : n == A[2] * (long)A[3] ? true : (object)DBNull.Value; } }
        public object ClearContents() { s.Free(); foreach (var (r, c) in s.Map.Keys.Where(k => Holds(k.R, k.C)).ToList()) s.Put(r, c, null, false); return true; }
        public object Clear() { s.Free(); foreach (var k in s.Map.Keys.Where(k => Holds(k.R, k.C)).ToList()) s.Map.Remove(k); return true; }
        public FRange SpecialCells(Excel.XlCellType type, object value)
        {
            var hit = s.Map.Where(x => Holds(x.Key.R, x.Key.C) && x.Value.F != null == (type == Excel.XlCellType.xlCellTypeFormulas) && s.Value(x.Key.R, x.Key.C) is int).Select(x => new[] { x.Key.R, x.Key.C, 1, 1 }).ToArray();
            return hit.Length > 0 ? new FRange(s, hit) : throw Refuse("No cells were found.");
        }
        public object Insert(object shift, object origin)
        {
            s.Free();
            foreach (var t in s.Tables.Where(t => t.A[0] >= A[0] && t.A[1] < A[1] + A[3] && t.A[1] + t.A[3] > A[1]))
            {
                if (t.A[1] < A[1] || t.A[1] + t.A[3] > A[1] + A[3]) throw Refuse("This operation is not allowed. The operation is attempting to shift cells in a table on your worksheet.");
                t.A[0] += A[2];
            }
            foreach (var x in s.Map.Where(x => x.Key.R >= A[0] && x.Key.C >= A[1] && x.Key.C < A[1] + A[3]).Reverse().ToList())
            {
                s.Map.Remove(x.Key);
                if (x.Value.F != null) x.Value.F = A1.FromR1C1(A1.ToR1C1(x.Value.F, x.Key.R, x.Key.C), x.Key.R + A[2], x.Key.C);
                s.Map[(x.Key.R + A[2], x.Key.C)] = x.Value;
            }
            foreach (var m in s.Merged) if (m[0] >= A[0] && m[1] >= A[1] && m[1] + m[3] <= A[1] + A[3]) m[0] += A[2];
            return true;
        }

        // selection
        public object Select()
        {
            if (s.Book.ActiveSheet != s) throw Refuse("Select method of Range class failed");
            s.Book.Window.Selection = this; s.Book.Window.ActiveCell = new FRange(s, A[0], A[1], 1, 1);
            if (s.Book.App.EnableEvents) s.Book.App.Selected();
            return true;
        }
        public object Activate() { s.Book.Window.ActiveCell = this; return true; }
        public FTable ListObject => s.Tables.Find(t => t.Range.Holds(A[0], A[1]));

        // merged cells
        int[] MergeAt(int r, int c) => s.Merged.Find(m => r >= m[0] && r < m[0] + m[2] && c >= m[1] && c < m[1] + m[3]);
        public object MergeCells { get { int n = Places().Count(p => MergeAt(p.R, p.C) != null); return n == 0 ? false : n == A[2] * A[3] ? true : (object)DBNull.Value; } }
        public FRange MergeArea => new FRange(s, new[] { MergeAt(A[0], A[1]) ?? A });
        public void Merge(object across) { s.Free(); s.Merged.Add((int[])A.Clone()); }

        // looks
        public object Get(string what, object usual)
        {
            object first = null;
            foreach (var (r, c) in Places())
            {
                object v = s.Map.TryGetValue((r, c), out var x) && x.Looks.TryGetValue(what, out object y) ? y : usual;
                if (first == null) first = v; else if (!first.Equals(v)) return DBNull.Value;
            }
            return first;
        }
        public void Set(string what, object v) { s.Free(); foreach (var (r, c) in Places().ToList()) s.At(r, c).Looks[what] = v; }
        public object NumberFormat { get => Get("NumberFormat", "General"); set => Set("NumberFormat", value); }
        public object HorizontalAlignment { get => Get("Align", 1); set => Set("Align", value); }
        public object WrapText { get => Get("Wrap", false); set => Set("Wrap", value); }
        public FLook Font => new FLook(this, typeof(Excel.Font));
        public FLook Interior => new FLook(this, typeof(Excel.Interior));
        public FLines Borders => new FLines(s, A);
        double Width1(int c) => s.Widths.TryGetValue(c, out double w) ? w : 8.43;
        public object ColumnWidth
        {
            get { var w = Enumerable.Range(A[1], A[3]).Select(Width1).Distinct().ToList(); return w.Count == 1 ? w[0] : (object)DBNull.Value; }
            set { s.Free(); for (int c = A[1]; c < A[1] + A[3]; c++) s.Widths[c] = Convert.ToDouble(value); }
        }
        public object AutoFit() { for (int c = A[1]; c < A[1] + A[3]; c++) s.Widths[c] = s.Map.Where(x => x.Key.C == c && Holds(x.Key.R, c)).Select(x => (Convert.ToString(s.Value(x.Key.R, c)) ?? "").Length + 1.0).DefaultIfEmpty(8.43).Max(); return true; }

        // filter
        public object AutoFilter(object field, object one, object how, object two, object arrow)
        {
            var t = s.Tables.First(x => x.A[0] == A[0] && x.A[1] == A[1]);
            t.Filters[Convert.ToInt32(field)] = one == null ? null : new FFilter { On = true, Criteria1 = one, Operator = (Excel.XlAutoFilterOperator)how, Criteria2 = two };
            return true;
        }
    }

    /// <summary>Font and fill.</summary>
    sealed class FLook : Fake
    {
        readonly FRange r;
        readonly Type kind;
        public FLook(FRange r, Type kind) { this.r = r; this.kind = kind; }
        public override Type Kind => kind;
        bool Fill => kind == typeof(Excel.Interior);
        public object Bold { get => r.Get("Bold", false); set => r.Set("Bold", value); }
        public object Italic { get => r.Get("Italic", false); set => r.Set("Italic", value); }
        public object Name { get => r.Get("Name", "Calibri"); set => r.Set("Name", value); }
        public object Size { get => r.Get("Size", 11.0); set => r.Set("Size", value); }
        public object Color
        {
            get { object c = r.Get(Fill ? "Fill" : "Color", Fill ? (object)16777215.0 : Usual); return c is DBNull && Fill || Usual.Equals(c) ? 0.0 : c; }
            set { r.Set(Fill ? "Fill" : "Color", Convert.ToDouble(value)); if (Fill) r.Set("Pattern", 1); }
        }
        const string Usual = "theme";  // text that nobody coloured has a colour of the theme, which is not the same as the number for black
        public object ThemeColor { get { object c = r.Get("Color", Usual); return c is DBNull ? c : Usual.Equals(c) ? 2 : throw new ArgumentException(); } set => r.Set("Color", Usual); }
        public object TintAndShade { get => 0.0; set { } }
        public object Pattern { get => r.Get("Pattern", -4142); set { r.Set("Pattern", value); if (value.Equals(-4142)) r.Set("Fill", 16777215.0); } }
    }

    /// <summary>The lines around cells. Two cells share the line between them.</summary>
    sealed class FLines : Fake
    {
        readonly FSheet s;
        readonly int[] a;
        readonly int side;
        public FLines(FSheet s, int[] a, int side = 0) { this.s = s; this.a = a; this.side = side; }
        public override Type Kind => side == 0 ? typeof(Excel.Borders) : typeof(Excel.Border);
        public FLines get_Item(Excel.XlBordersIndex i) => new FLines(s, a, (int)i);
        IEnumerable<(int, int, bool)> Places()  // row, column, and whether it is the line to the left of that cell or the one above
        {
            int r = a[0], c = a[1], r2 = r + a[2], c2 = c + a[3];
            if (side == 7 || side == 10) for (int i = r; i < r2; i++) yield return (i, side == 7 ? c : c2, true);
            else if (side == 8 || side == 9) for (int j = c; j < c2; j++) yield return (side == 8 ? r : r2, j, false);
            else for (int i = r; i < r2; i++) for (int j = c; j < c2; j++) if (side == 11 ? j > c : i > r) yield return (i, j, side == 11);
        }
        object Get(string what, object usual)
        {
            var v = Places().Select(p => s.Lines.TryGetValue(p, out var x) && x.TryGetValue(what, out object y) ? y : usual).Distinct().ToList();
            return v.Count == 1 ? v[0] : DBNull.Value;
        }
        void Set(string what, object v) { s.Free(); foreach (var p in Places()) { if (!s.Lines.TryGetValue(p, out var x)) s.Lines[p] = x = new Dictionary<string, object>(); x[what] = v; } }
        public object LineStyle { get => Get("LineStyle", -4142); set => Set("LineStyle", value); }
        public object Weight { get => Get("Weight", 2); set => Set("Weight", value); }
        public object Color { get => Get("Color", 0.0); set => Set("Color", Convert.ToDouble(value)); }
    }

    // ---------- tables ----------
    sealed class FTables : FList
    {
        readonly FSheet s;
        public FTables(FSheet s) : base(typeof(Excel.ListObjects), s.Tables) { this.s = s; }
        public FTable Add(object kind, object source, object link, object headers)
        {
            s.Free();
            var r = (FRange)source;
            if (s.Tables.Any(t => s.Book.App.Intersect(t.Range, r) != null)) throw Refuse("A table cannot overlap another table.");
            var names = s.Book.All.SelectMany(x => x.Tables).Select(t => t.Name).ToHashSet();
            int i = 1; while (names.Contains("Table" + i)) i++;
            var made = new FTable(s, (int[])r.A.Clone(), "Table" + i);
            s.Tables.Add(made);
            return made;
        }
    }

    sealed class FTable : Fake
    {
        public override Type Kind => typeof(Excel.ListObject);
        public readonly FSheet S;
        public readonly int[] A;
        public readonly Dictionary<int, FFilter> Filters = new Dictionary<int, FFilter>();
        string name;
        public FTable(FSheet s, int[] a, string name) { S = s; A = a; this.name = name; }
        public string Name
        {
            get => name;
            set
            {
                if (!Regex.IsMatch(value, @"^[\p{L}_\\][\p{L}\p{N}_.\\]*$") || S.Book.All.SelectMany(x => x.Tables).Any(t => t != this && t.name.Equals(value, StringComparison.OrdinalIgnoreCase))) throw Refuse("The name that you entered is not valid.");
                name = value;
            }
        }
        public string Comment { get; set; } = "";
        public object TableStyle { get; set; }
        public bool ShowHeaders => true;
        bool totals;
        readonly Dictionary<int, object> sums = new Dictionary<int, object>();  // Excel remembers the totals row while it is not shown
        public bool ShowTotals
        {
            get => totals;
            set
            {
                S.Free();
                if (value == totals) return;
                int row = A[0] + A[2] - (value ? 0 : 1);
                if (value)
                {
                    if (Enumerable.Range(A[1], A[3]).Any(c => S.Map.ContainsKey((row, c)))) new FRange(S, row, A[1], 1, A[3]).Insert(null, null);  // what is below makes room
                    if (sums.Count == 0) { sums[0] = "Total"; sums[A[3] - 1] = "=SUBTOTAL(103,[" + S.Value(A[0], A[1] + A[3] - 1) + "])"; }
                    foreach (var x in sums) S.Put(row, A[1] + x.Key, x.Value, false);
                }
                else
                {
                    sums.Clear();
                    for (int j = 0; j < A[3]; j++) if (S.Map.Remove((row, A[1] + j), out var x)) sums[j] = x.F ?? x.V;
                }
                A[2] += value ? 1 : -1;
                totals = value;
            }
        }
        public object Parent => S;
        public FRange Range => new FRange(S, new[] { A });
        public FRange HeaderRowRange => new FRange(S, A[0], A[1], 1, A[3]);
        public FRange DataBodyRange => new FRange(S, A[0] + 1, A[1], A[2] - (totals ? 2 : 1), A[3]);
        public FColumns ListColumns => new FColumns(this);
        public FAutoFilter AutoFilter => new FAutoFilter(this);
        public void Delete() { S.Free(); Range.Clear(); S.Tables.Remove(this); }
        public void Resize(FRange r)
        {
            S.Free();
            if (r.Row != A[0]) throw Refuse("The headers must stay in the same row.");
            if (S.Tables.Any(t => t != this && S.Book.App.Intersect(t.Range, r) != null)) throw Refuse("A table cannot overlap another table.");
            if (S.Merged.Any(m => S.Book.App.Intersect(new FRange(S, m[0], m[1], m[2], m[3]), r) != null)) throw Refuse("A table cannot overlap merged cells.");
            int end = A[0] + A[2], right = A[1] + A[3];
            for (int i = end; i < r.Row + r.A[2]; i++)
                for (int j = A[1]; j < right; j++)
                    if (S.Map.TryGetValue((end - 1, j), out var x) && x.F != null) S.At(i, j).F = A1.FromR1C1(A1.ToR1C1(x.F, end - 1, j), i, j);  // Excel copies formulas down
            A[2] = r.A[2];
            for (int j = right; j < r.Column + r.A[3]; j++) { A[3]++; Title(j); }
            A[3] = r.A[3];
        }
        /// <summary>The cells beside a table move when it gets or loses a column.</summary>
        public void Shift(int from, int by)
        {
            foreach (var x in S.Map.Where(x => x.Key.R >= A[0] && x.Key.R < A[0] + A[2] && x.Key.C >= from).OrderBy(x => -by * x.Key.C).ToList()) { S.Map.Remove(x.Key); S.Map[(x.Key.R, x.Key.C + by)] = x.Value; }
            S.Merged.RemoveAll(m => m[1] >= from && m[0] < A[0] + A[2] && m[0] + m[2] > A[0] && (m[0] < A[0] || m[0] + m[2] > A[0] + A[2]));  // only a part of them moves: taken as below a table, where Excel unmerges them without asking
            foreach (var m in S.Merged.Where(m => m[1] >= from && m[0] >= A[0] && m[0] + m[2] <= A[0] + A[2])) m[1] += by;
        }
        public void Title(int column) { if (S.Value(A[0], column) == null) S.Put(A[0], column, "'Column" + (column - A[1] + 1), false); }
    }

    sealed class FColumns : FList
    {
        readonly FTable t;
        public FColumns(FTable t) : base(typeof(Excel.ListColumns), Enumerable.Range(1, t.A[3]).Select(i => new FColumn(t, i))) { this.t = t; }
        public FColumn Add(object position)
        {
            t.S.Free();
            t.Shift(t.A[1] + t.A[3], 1);
            t.Title(t.A[1] + t.A[3]);
            return new FColumn(t, ++t.A[3]);
        }
    }

    sealed class FColumn : Fake
    {
        public override Type Kind => typeof(Excel.ListColumn);
        readonly FTable t;
        public FColumn(FTable t, int index) { this.t = t; Index = index; }
        public int Index { get; }
        public string Name => Convert.ToString(t.S.Value(t.A[0], t.A[1] + Index - 1), CultureInfo.InvariantCulture);
        public FRange Total => t.ShowTotals ? new FRange(t.S, t.A[0] + t.A[2] - 1, t.A[1] + Index - 1, 1, 1) : null;
        public void Delete()
        {
            t.S.Free();
            int c = t.A[1] + Index - 1;
            for (int r = t.A[0]; r < t.A[0] + t.A[2]; r++) t.S.Map.Remove((r, c));
            t.Shift(c + 1, -1);
            t.A[3]--;
        }
    }

    sealed class FFilter : Fake
    {
        public override Type Kind => typeof(Excel.Filter);
        public bool On { get; set; }
        public Excel.XlAutoFilterOperator Operator { get; set; }
        public object Criteria1 { get; set; }
        public object Criteria2 { get; set; }
    }

    sealed class FAutoFilter : Fake
    {
        public override Type Kind => typeof(Excel.AutoFilter);
        readonly FTable t;
        public FAutoFilter(FTable t) { this.t = t; }
        public bool FilterMode => t.Filters.Count > 0;
        public void ShowAllData() => t.Filters.Clear();
        public FList Filters => new FList(typeof(Excel.Filters), Enumerable.Range(1, t.A[3]).Select(i => t.Filters.TryGetValue(i, out var f) ? f : new FFilter()));
    }

    // ---------- charts ----------
    sealed class FShapes : Fake
    {
        public override Type Kind => typeof(Excel.Shapes);
        readonly FSheet s;
        public FShapes(FSheet s) { this.s = s; }
        public IEnumerator GetEnumerator() => new object[0].GetEnumerator();
        public Fake AddChart2(object style, object type, object left, object top, object width, object height, object newLayout)
        {
            var o = new FAny(typeof(Excel.ChartObject)); var c = new FAny(typeof(Excel.Chart)); var shape = new FAny(typeof(Excel.Shape));
            o.Has["Name"] = "Chart " + (s.Charts.Count + 1); o.Has["Chart"] = c; o.Has["Parent"] = s; o.OnDelete = () => s.Charts.Remove(o);
            c.Has["Parent"] = o; c.Has["ChartType"] = (Excel.XlChartType)Convert.ToInt32(type); shape.Has["Chart"] = c;
            c.Has["SeriesCollection"] = new FList(typeof(Excel.SeriesCollection), new[] { "S1", "S2" }.Select(n => { var x = new FAny(typeof(Excel.Series)); x.Has["Name"] = n; return x; }));
            c.Has["ChartGroups"] = new FList(typeof(Excel.ChartGroups), new[] { new FAny(typeof(Excel.ChartGroup)) });
            s.Charts.Add(o);
            return shape;
        }
    }
}

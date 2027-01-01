using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>The steps around formulas: calculating without writing, which formulas there are, data tables and scenarios.</summary>
    sealed partial class Steps
    {
        static readonly string[] FormulaReads = { "evaluate", "formulas", "scenarios" };

        object ForFormulas(string step, Excel.Worksheet ws, Excel.Range r, object[] a)
        {
            switch (step)
            {
                case "evaluate": return ((object[])a[0]).Select(f => { try { return Evaluate(ws, (string)f, Int(a, 1)); } catch (StepError e) { return e.Message; } }).ToArray();
                case "formulas": return FormulaBlocks(r, Int(a, 0));
                case "try": return Try(((object[])a[0]).Select((x, i) => Made<Excel.Range>((object[])a[0], i)).ToList(), (object[])a[1], ((object[])a[2]).Select((x, i) => Made<Excel.Range>((object[])a[2], i)).ToList());
                case "data.table":
                    try { r.Table(a[0] == null ? Skip : Made<Excel.Range>(a, 0), a[1] == null ? Skip : Made<Excel.Range>(a, 1)); return true; }
                    catch (COMException e) when (!Bridge.IsBusy(e) && !r.Worksheet.ProtectContents) { throw new StepError("InvalidArgument", "Excel cannot make this table: " + e.Message); }
                case "scenarios": return Scenarios(ws).Cast<Excel.Scenario>().Select(s => new Dictionary<string, object> { ["name"] = s.Name, ["cells"] = Local(s.ChangingCells), ["values"] = ((Array)(object)s.Values[Skip]).Cast<object>().Select(English).ToArray(), ["comment"] = s.Comment }).ToArray();
                case "scenario.add":
                    try { Scenarios(ws).Add((string)a[0], Range(ws, a[1]), a[2], a[3] ?? Skip, Skip, Skip); return true; }
                    catch (COMException e) when (!Bridge.IsBusy(e) && !ws.ProtectContents) { throw new StepError("InvalidArgument", "Excel does not accept the scenario “" + a[0] + "”. It can change at most 32 cells, and its name must be new on this sheet"); }
                case "scenario.show": Scenario(ws, (string)a[0]).Show(); return true;
                case "scenario.delete": Scenario(ws, (string)a[0]).Delete(); return true;
            }
            return null;
        }

        // ---------- calculating without writing ----------
        /// <summary>
        /// The functions that a formula may call here. Evaluate of Excel also runs macros by their name, and nobody is asked first, so only what is known to
        /// do no more than calculate. Left out on purpose: WEBSERVICE, IMAGE, RTD, STOCKHISTORY, CUBE…, COPILOT, PY, CALL and the like, which reach outside the workbook;
        /// LAMBDA, MAP and the like, which can take a macro as the function; INDIRECT, which can read another workbook without the user's yes.
        /// </summary>
        static readonly HashSet<string> Known = new HashSet<string>((
            "ABS ACOS ACOSH ACOT ACOTH AGGREGATE ARABIC ASIN ASINH ATAN ATAN2 ATANH BASE CEILING CEILING.MATH CEILING.PRECISE COMBIN COMBINA COS COSH COT COTH CSC CSCH DECIMAL DEGREES EVEN EXP FACT FACTDOUBLE " +
            "FLOOR FLOOR.MATH FLOOR.PRECISE GCD INT ISO.CEILING LCM LET LN LOG LOG10 MDETERM MINVERSE MMULT MOD MROUND MULTINOMIAL MUNIT ODD PERCENTOF PI POWER PRODUCT QUOTIENT RADIANS RAND RANDARRAY RANDBETWEEN ROMAN " +
            "ROUND ROUNDDOWN ROUNDUP SEC SECH SEQUENCE SERIESSUM SIGN SIN SINH SQRT SQRTPI SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 TAN TANH TRUNC " +
            "AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CORREL " +
            "COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COVAR COVARIANCE.P COVARIANCE.S DEVSQ EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FISHER FISHERINV FORECAST FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY " +
            "FORECAST.ETS.STAT FORECAST.LINEAR FREQUENCY GAMMA GAMMA.DIST GAMMA.INV GAMMALN GAMMALN.PRECISE GAUSS GEOMEAN GROWTH HARMEAN HYPGEOM.DIST INTERCEPT KURT LARGE LINEST LOGEST LOGNORM.DIST LOGNORM.INV MAX MAXA MAXIFS " +
            "MEDIAN MIN MINA MINIFS MODE MODE.MULT MODE.SNGL NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST NORMINV NORMSDIST NORMSINV PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK PERCENTRANK.EXC " +
            "PERCENTRANK.INC PERMUT PERMUTATIONA PHI POISSON.DIST PROB QUARTILE QUARTILE.EXC QUARTILE.INC RANK RANK.AVG RANK.EQ RSQ SKEW SKEW.P SLOPE SMALL STANDARDIZE STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA STEYX T.DIST " +
            "T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TREND TRIMMEAN TTEST VAR VAR.P VAR.S VARA VARP VARPA WEIBULL.DIST Z.TEST " +
            "ADDRESS AREAS CHOOSE CHOOSECOLS CHOOSEROWS COLUMN COLUMNS DROP EXPAND FILTER FORMULATEXT GETPIVOTDATA GROUPBY HLOOKUP HSTACK INDEX LOOKUP MATCH OFFSET PIVOTBY ROW ROWS SORT SORTBY TAKE TOCOL TOROW TRANSPOSE " +
            "TRIMRANGE UNIQUE VLOOKUP VSTACK WRAPCOLS WRAPROWS XLOOKUP XMATCH AND FALSE IF IFERROR IFNA IFS NOT OR SWITCH TRUE XOR " +
            "ARRAYTOTEXT ASC CHAR CLEAN CODE CONCAT CONCATENATE DBCS DOLLAR EXACT FIND FINDB FIXED LEFT LEFTB LEN LENB LOWER MID MIDB NUMBERVALUE PHONETIC PROPER REGEXEXTRACT REGEXREPLACE REGEXTEST REPLACE REPLACEB REPT RIGHT " +
            "RIGHTB SEARCH SEARCHB SUBSTITUTE T TEXT TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TRIM UNICHAR UNICODE UPPER VALUE VALUETOTEXT " +
            "DATE DATEDIF DATEVALUE DAY DAYS DAYS360 EDATE EOMONTH HOUR ISOWEEKNUM MINUTE MONTH NETWORKDAYS NETWORKDAYS.INTL NOW SECOND TIME TIMEVALUE TODAY WEEKDAY WEEKNUM WORKDAY WORKDAY.INTL YEAR YEARFRAC " +
            "CELL ERROR.TYPE ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISREF ISTEXT N NA SHEET SHEETS TYPE " +
            "ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC DB DDB DISC DOLLARDE DOLLARFR DURATION EFFECT FV FVSCHEDULE INTRATE IPMT IRR ISPMT MDURATION MIRR NOMINAL " +
            "NPER NPV ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PMT PPMT PRICE PRICEDISC PRICEMAT PV RATE RECEIVED RRI SLN SYD TBILLEQ TBILLPRICE TBILLYIELD VDB XIRR XNPV YIELD YIELDDISC YIELDMAT " +
            "DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP BIN2DEC BIN2HEX BIN2OCT BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CONVERT DEC2BIN DEC2HEX DEC2OCT DELTA ERF ERFC GESTEP HEX2BIN HEX2DEC " +
            "HEX2OCT OCT2BIN OCT2DEC OCT2HEX").Split(' '), StringComparer.OrdinalIgnoreCase);

        /// <summary>What a formula gives on this sheet: [rows, columns, the first values, at most so many].</summary>
        object Evaluate(Excel.Worksheet s, string formula, int most)
        {
            string f = "=" + formula.Trim().TrimStart('=');  // in English on every computer: Excel reads it in the language of this thread, see Bridge
            Check(formula, f);
            if (f.Length > 255) throw new StepError("InvalidArgument", "Excel calculates a formula of at most 255 characters without writing it, and this one has " + f.Length + ". Give sheet, so that its cells need no sheet name, or cut it in two: " + formula.Substring(0, 60) + "…");
            object v = s.Evaluate(f);
            if (v is int code && (code & 0xFFFF) == 2015 && f.Length < 230)  // #VALUE! is also what it says to a formula that it cannot read, and instead of a newer error
            {
                object kind = s.Evaluate("=IFERROR(ERROR.TYPE(" + f.Substring(1) + "),0)");
                if (kind is int) throw new StepError("InvalidFormula", "Excel does not accept this formula: " + formula);
                if (kind is double d && d >= 9 && d <= 14) v = new[] { 2045, 2046, 2047, 2048, 2049, 2050 }[(int)d - 9];
            }
            int rows = 1, columns = 1;
            if (v is Excel.Range r)
            {
                rows = r.Rows.Count; columns = r.Columns.Count;
                int w = Math.Min(columns, most), h = Math.Min(rows, Math.Max(1, most / w));
                return new object[] { rows, columns, Values(Part(r, 0, 0, h, w)) };
            }
            if (v is Array all && all.Rank == 1)  // {1,2,3}: one row
            {
                var row = new object[1, all.Length];
                for (int i = 0; i < all.Length; i++) row[0, i] = all.GetValue(all.GetLowerBound(0) + i);
                v = row;
            }
            var cells = Grid(v, x => x == null ? "" : x is int error ? ErrorText(error) : x);
            rows = cells.GetLength(0); columns = cells.GetLength(1);
            int wide = Math.Min(columns, most), high = Math.Min(rows, Math.Max(1, most / wide));
            if (wide == columns && high == rows) return new object[] { rows, columns, cells };
            var first = new object[high, wide];
            for (int i = 0; i < high; i++) for (int j = 0; j < wide; j++) first[i, j] = cells[i, j];
            return new object[] { rows, columns, first };
        }

        /// <summary>Is this a formula that only calculates, and only with this workbook?</summary>
        void Check(string formula, string f)
        {
            var sheets = new HashSet<string>(book.Worksheets.Cast<Excel.Worksheet>().Select(w => w.Name), StringComparer.CurrentCultureIgnoreCase);
            StepError No(string why) => new StepError("InvalidArgument", why + ": " + formula);
            string At(string at)
            {
                if (at.Contains("[") || at.Contains("]")) throw No("This formula reads another workbook. To calculate there, give workbook");
                foreach (string name in at.Split(':')) if (!sheets.Contains(name)) throw No("There is no sheet named " + name);
                return "";
            }
            // from left to right, because each of these can hold the signs of the others: texts, names of sheets in quotes, names of columns
            string bare = Regex.Replace(f, "\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|\\[(?:[^\\[\\]']|'.)*\\]", m => m.Value[0] == '"' ? "0" : m.Value[0] == '[' ? "]" : At(m.Value.Substring(1, m.Length - 2).Replace("''", "'")));
            bare = Regex.Replace(bare, @"([\p{L}\p{N}_.:\\\[\]]+)!", m => At(m.Groups[1].Value));
            if (Regex.IsMatch(bare, "[\"']|\\)\\s*\\(")) throw No("Excel cannot calculate this without writing it");
            bare = Regex.Replace(bare, @"(?<![\p{L}\p{N}_.\\])\$?[A-Za-z]{1,3}(\$?\d+|:\$?[A-Za-z]{1,3})(?![\p{L}\p{N}_.\\(])", "0");  // cells and columns
            bool takes = Regex.IsMatch(bare, @"(GROUPBY|PIVOTBY)\s*\(", RegexOptions.IgnoreCase);  // these take a function by its name, and a macro is one too
            foreach (Match m in Regex.Matches(bare, @"(?<![\p{L}\p{N}_.\\])([\p{L}_\\][\p{L}\p{N}_.\\]*)(\s*\()?"))
            {
                string name = Regex.Replace(m.Groups[1].Value, @"^_xlfn\.(_xlws\.)?", "", RegexOptions.IgnoreCase);
                if (Known.Contains(name)) continue;
                if (m.Groups[2].Success) throw No(name + " is not a function that can be calculated here. Macros, LAMBDA, INDIRECT and functions that reach outside the workbook cannot. Use another function, or write the formula in a cell");
                if (takes && !Names(book).Any(n => Same(n.Name, name)) && Table(name, true) == null) throw No(name + " is not known in this workbook");
            }
        }

        // ---------- which formulas there are ----------
        /// <summary>
        /// The formulas of a range. Cells that hold the same one, copied down or across, are one block: [row, column, rows, columns, the formula of its first cell, a number that
        /// is the same for blocks with the same formula]. Null at the end: there are more than so many.
        /// </summary>
        object FormulaBlocks(Excel.Range r, int most)
        {
            var used = app.Intersect(r, r.Worksheet.UsedRange);
            var done = new List<object[]>();
            if (used == null) return done;
            var numbers = new Dictionary<string, int>();
            var above = new Dictionary<string, object[]>();
            int rows = used.Rows.Count, columns = used.Columns.Count, step = Math.Max(1, 50000 / columns), top = used.Row - 1, left = used.Column - 1;
            for (int i = 0; i < rows; i += step)
            {
                var part = Part(used, i, 0, Math.Min(step, rows - i), columns);
                if (false.Equals((object)part.HasFormula)) { above.Clear(); continue; }
                object[,] v = Values(part), f = Formulas(part, true), first = new object[f.GetLength(0), columns];
                Read(part, false, first, 0, 0, f.GetLength(0), columns);
                for (int y = 0; y < f.GetLength(0); y++)
                {
                    var here = new Dictionary<string, object[]>();
                    for (int x = 0; x < columns; x++)
                    {
                        if (!(f[y, x] is string text) || !text.StartsWith("=", StringComparison.Ordinal) || text.Equals(v[y, x])) continue;
                        int from = x;
                        while (x + 1 < columns && text.Equals(f[y, x + 1])) x++;
                        string key = from + ":" + x + ":" + text;
                        if (above.TryGetValue(key, out object[] b)) b[2] = (int)b[2] + 1;
                        else
                        {
                            if (done.Count == most) { done.Add(null); return done; }
                            if (!numbers.TryGetValue(text, out int n)) numbers[text] = n = numbers.Count + 1;
                            b = new object[] { top + i + y, left + from, 1, x - from + 1, first[y, from], n };
                            done.Add(b);
                        }
                        here[key] = b;
                    }
                    above = here;
                }
            }
            return done;
        }

        // ---------- what if ----------
        /// <summary>What do these formulas give when these cells hold other values? One row of results for each case. The cells get back what they had.</summary>
        object Try(List<Excel.Range> inputs, object[] cases, List<Excel.Range> results)
        {
            foreach (var c in inputs) if (!false.Equals((object)c.HasFormula)) throw new StepError("InvalidArgument", Address(c) + " holds a formula. An input must be a cell with a value that was typed");
            var was = inputs.Select(c => (object)c.Value2).ToList();
            var mode = app.Calculation;
            bool saved = book.Saved;
            var all = new List<object>();
            bool events = app.EnableEvents;
            try
            {
                app.EnableEvents = false;  // the macros of the user may not see these values
                app.Calculation = Excel.XlCalculation.xlCalculationManual;  // once for each case, not once for each cell
                foreach (object[] values in cases)
                {
                    for (int i = 0; i < inputs.Count; i++) if (values[i] != null) inputs[i].Value2 = values[i]; else PutBack(inputs[i], was[i]);
                    app.Calculate();
                    all.Add(results.Select(c => Values(c)[0, 0]).ToArray());
                }
            }
            finally
            {
                for (int i = 0; i < inputs.Count; i++) PutBack(inputs[i], was[i]);
                app.Calculate();
                app.Calculation = mode;
                app.EnableEvents = events;
                book.Saved = saved;
            }
            return all;
        }

        /// <summary>A text such as 007 would come back as the number 7.</summary>
        static void PutBack(Excel.Range cell, object was)
        {
            cell.Value2 = was;
            if (was is string s && !s.Equals((object)cell.Value2)) cell.Value2 = "'" + s;
        }

        static Excel.Scenarios Scenarios(Excel.Worksheet s) => (Excel.Scenarios)(object)s.Scenarios(Skip);
        static Excel.Scenario Scenario(Excel.Worksheet s, string name) => Scenarios(s).Cast<Excel.Scenario>().FirstOrDefault(x => Same(x.Name, name)) ?? throw new StepError("ItemNotFound", "There is no scenario named " + name + " on " + s.Name);
    }
}

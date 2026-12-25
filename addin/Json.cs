using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ClaudeXDatabricks
{
    /// <summary>JSON between the page and Excel. Numbers are doubles and keep every digit; a list is object[], an object is a Dictionary.</summary>
    static class Json
    {
        static readonly CultureInfo Plain = CultureInfo.InvariantCulture;

        public static object Read(string s)
        {
            int i = 0;
            object v = Value(s, ref i);
            Space(s, ref i);
            if (i != s.Length) throw new FormatException("Unexpected text after the JSON");
            return v;
        }

        static void Space(string s, ref int i) { while (i < s.Length && s[i] <= ' ') i++; }

        static object Value(string s, ref int i)
        {
            Space(s, ref i);
            char c = s[i];
            if (c == '"') return Text(s, ref i);
            if (c == '[')
            {
                var list = new List<object>();
                i++; Space(s, ref i);
                if (s[i] == ']') { i++; return new object[0]; }
                while (true)
                {
                    list.Add(Value(s, ref i));
                    Space(s, ref i);
                    if (s[i++] == ']') return list.ToArray();
                    if (s[i - 1] != ',') throw new FormatException("Expected , or ] at " + (i - 1));
                }
            }
            if (c == '{')
            {
                var map = new Dictionary<string, object>();
                i++; Space(s, ref i);
                if (s[i] == '}') { i++; return map; }
                while (true)
                {
                    Space(s, ref i);
                    string key = Text(s, ref i);
                    Space(s, ref i);
                    if (s[i++] != ':') throw new FormatException("Expected : at " + (i - 1));
                    map[key] = Value(s, ref i);
                    Space(s, ref i);
                    if (s[i++] == '}') return map;
                    if (s[i - 1] != ',') throw new FormatException("Expected , or } at " + (i - 1));
                }
            }
            int from = i;
            while (i < s.Length && ",]} \t\r\n".IndexOf(s[i]) < 0) i++;
            string word = s.Substring(from, i - from);
            switch (word)
            {
                case "null": return null;
                case "true": return true;
                case "false": return false;
                default: return double.Parse(word, NumberStyles.Float, Plain);
            }
        }

        static string Text(string s, ref int i)
        {
            if (s[i] != '"') throw new FormatException("Expected a text at " + i);
            int from = ++i;
            while (s[i] != '"' && s[i] != '\\') i++;
            if (s[i] == '"') return s.Substring(from, i++ - from);
            var b = new StringBuilder(s, from, i - from, i - from + 64);
            while (true)
            {
                char c = s[i++];
                if (c == '"') return b.ToString();
                if (c != '\\') { b.Append(c); continue; }
                c = s[i++];
                if (c == 'u') { b.Append((char)int.Parse(s.Substring(i, 4), NumberStyles.HexNumber, Plain)); i += 4; }
                else b.Append(c == 'n' ? '\n' : c == 't' ? '\t' : c == 'r' ? '\r' : c == 'b' ? '\b' : c == 'f' ? '\f' : c);
            }
        }

        public static string Write(object v)
        {
            var b = new StringBuilder();
            Write(b, v);
            return b.ToString();
        }

        static void Write(StringBuilder b, object v)
        {
            if (v == null || v is DBNull) b.Append("null");
            else if (v is string s) Quote(b, s);
            else if (v is bool yes) b.Append(yes ? "true" : "false");
            else if (v is double d) b.Append(Number(d));
            else if (v is int || v is long) b.Append(((IConvertible)v).ToString(Plain));
            else if (v is IDictionary map)
            {
                char sep = '{';
                foreach (DictionaryEntry e in map) { b.Append(sep); Quote(b, (string)e.Key); b.Append(':'); Write(b, e.Value); sep = ','; }
                b.Append(sep == '{' ? "{}" : "}");
            }
            else if (v is object[,] grid)  // cells: a list of rows
            {
                int r0 = grid.GetLowerBound(0), r1 = grid.GetUpperBound(0), c0 = grid.GetLowerBound(1), c1 = grid.GetUpperBound(1);
                b.Append('[');
                for (int r = r0; r <= r1; r++)
                {
                    b.Append(r > r0 ? ",[" : "[");
                    for (int c = c0; c <= c1; c++) { if (c > c0) b.Append(','); Write(b, grid[r, c]); }
                    b.Append(']');
                }
                b.Append(']');
            }
            else if (v is IEnumerable list)
            {
                char sep = '[';
                foreach (object x in list) { b.Append(sep); Write(b, x); sep = ','; }
                b.Append(sep == '[' ? "[]" : "]");
            }
            else throw new ArgumentException("Cannot write a " + v.GetType().Name + " as JSON");
        }

        /// <summary>The shortest text that reads back as the same number ("R" does not always do that in .NET Framework).</summary>
        public static string Number(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return "null";
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return ((long)d).ToString(Plain);
            string s = d.ToString("G15", Plain);
            return double.Parse(s, NumberStyles.Float, Plain) == d ? s : d.ToString("G17", Plain);
        }

        static void Quote(StringBuilder b, string s)
        {
            b.Append('"');
            foreach (char c in s)
            {
                if (c == '"' || c == '\\') b.Append('\\').Append(c);
                else if (c < ' ') b.Append("\\u").Append(((int)c).ToString("x4", Plain));
                else b.Append(c);
            }
            b.Append('"');
        }
    }
}

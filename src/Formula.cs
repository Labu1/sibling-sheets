// Extracts the links between cells: which cell feeds which.
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SiblingSheets
{
    public class Ref { public string Sheet; public int R1, C1, R2, C2; public bool Single { get { return R1 == R2 && C1 == C2; } } }

    public static class Formula
    {
        const string SHEET = @"(?:(?<sheet>'(?:[^']|'')+'|(?:\[\d+\])?[\p{L}_][\p{L}\p{N}_\.]*)!)?";
        // Order matters: text, cell/range, whole column, whole row, function, name, number
        static readonly Regex token = new Regex(
            @"(?<text>""(?:[^""]|"""")*"")" +
            @"|(?<![\p{L}\p{N}_\.\$])" + SHEET + @"(?:" +
                @"(?<a1>\$?[A-Za-z]{1,3})(?<b1>\$?[1-9]\d{0,6})(?::(?<a2>\$?[A-Za-z]{1,3})(?<b2>\$?[1-9]\d{0,6}))?(?![\p{L}\p{N}_\.\(])" +
                @"|(?<k1>\$?[A-Za-z]{1,3}):(?<k2>\$?[A-Za-z]{1,3})(?![\p{L}\p{N}_\.\(])" +
                @"|(?<s1>\$?[1-9]\d{0,6}):(?<s2>\$?[1-9]\d{0,6})(?![\p{L}\p{N}_\.])" +
                @"|(?<func>[\p{L}_][\p{L}\p{N}_\.]*)(?=\()" +
                @"|(?<name>[\p{L}_\\][\p{L}\p{N}_\.\\]*)(?<table>\[(?:[^\[\]]|\[[^\[\]]*\])*\])?)" +
            @"|(?<number>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\.\d+)",
            RegexOptions.Compiled | RegexOptions.ExplicitCapture);

        static string ShiftPart(string p, int d, bool column)
        {
            if (p.StartsWith("$")) return p;
            if (column) { int n = Util.ColumnNumber(p) + d; return n < 1 ? "#" : Util.ColumnName(n); }
            return (int.Parse(p) + d).ToString();
        }

        // Moves a shared formula to another cell (shifts relative addresses).
        public static string Shift(string f, int dr, int dc)
        {
            return token.Replace(f, m =>
            {
                string sheetPrefix = m.Groups["sheet"].Success ? m.Groups["sheet"].Value + "!" : "";
                if (m.Groups["a1"].Success)
                {
                    var s = sheetPrefix + ShiftPart(m.Groups["a1"].Value, dc, true) + ShiftPart(m.Groups["b1"].Value, dr, false);
                    if (m.Groups["a2"].Success) s += ":" + ShiftPart(m.Groups["a2"].Value, dc, true) + ShiftPart(m.Groups["b2"].Value, dr, false);
                    return s;
                }
                if (m.Groups["k1"].Success) return sheetPrefix + ShiftPart(m.Groups["k1"].Value, dc, true) + ":" + ShiftPart(m.Groups["k2"].Value, dc, true);
                if (m.Groups["s1"].Success) return sheetPrefix + ShiftPart(m.Groups["s1"].Value, dr, false) + ":" + ShiftPart(m.Groups["s2"].Value, dr, false);
                return m.Value;
            });
        }

        static Ref MakeRef(Match m, Cell h)
        {
            string s = m.Groups["sheet"].Success ? m.Groups["sheet"].Value.Trim('\'').Replace("''", "'") : h.Sheet.Name;
            Func<string, int> R = x => int.Parse(x.TrimStart('$')), C = x => Util.ColumnNumber(x.TrimStart('$'));
            int r1, r2, c1, c2;
            if (m.Groups["a1"].Success)
            {
                r1 = R(m.Groups["b1"].Value); c1 = C(m.Groups["a1"].Value);
                r2 = m.Groups["b2"].Success ? R(m.Groups["b2"].Value) : r1; c2 = m.Groups["a2"].Success ? C(m.Groups["a2"].Value) : c1;
            }
            else if (m.Groups["k1"].Success) { r1 = 1; r2 = 1048576; c1 = C(m.Groups["k1"].Value); c2 = C(m.Groups["k2"].Value); }
            else if (m.Groups["s1"].Success) { c1 = 1; c2 = 16384; r1 = R(m.Groups["s1"].Value); r2 = R(m.Groups["s2"].Value); }
            else return null;
            return new Ref { Sheet = s, R1 = Math.Min(r1, r2), R2 = Math.Max(r1, r2), C1 = Math.Min(c1, c2), C2 = Math.Max(c1, c2) };
        }

        static Ref ResolveName(string name, Cell h)
        {
            string t;
            if (!h.Sheet.Book.Names.TryGetValue(name, out t)) return null;
            var m = token.Match(t);
            return m.Success && m.Length == t.Length ? MakeRef(m, h) : null;
        }

        public static List<Ref> Refs(Cell h, out bool indirect)
        {
            var l = new List<Ref>(); indirect = false;
            foreach (Match m in token.Matches(h.Formula))
            {
                if (m.Groups["text"].Success || m.Groups["number"].Success) continue;
                if (m.Groups["func"].Success)
                {
                    var f = m.Groups["func"].Value.ToUpperInvariant();
                    if (f == "INDIRECT" || f == "OFFSET") indirect = true;
                    continue;
                }
                if (m.Groups["table"].Success) { indirect = true; continue; }
                Ref b = m.Groups["name"].Success ? ResolveName(m.Groups["name"].Value, h) : MakeRef(m, h);
                if (b != null) l.Add(b);
            }
            return l;
        }

        // Formula pattern without addresses. If x is given, a reference to that cell becomes "X".
        public static string Pattern(Cell h, Cell x)
        {
            var sb = new StringBuilder(); int last = 0; string f = h.Formula;
            foreach (Match m in token.Matches(f))
            {
                sb.Append(NoSpaces(f.Substring(last, m.Index - last)));
                last = m.Index + m.Length;
                if (m.Groups["text"].Success || m.Groups["number"].Success) { sb.Append(m.Value); continue; }
                if (m.Groups["func"].Success) { sb.Append(m.Value.ToUpperInvariant()); continue; }
                Ref b = m.Groups["name"].Success ? ResolveName(m.Groups["name"].Value, h) : MakeRef(m, h);
                if (b == null) { sb.Append(m.Value.ToUpperInvariant()); continue; }
                bool contains = x != null && Covers(b, x);
                sb.Append(b.Single ? (contains ? "X" : "#") : (contains ? "[X]" : "[#]"));
            }
            sb.Append(NoSpaces(f.Substring(last)));
            return sb.ToString().Replace("$", "");
        }
        static string NoSpaces(string s) { return s.Replace(" ", "").Replace("\n", "").Replace("\r", ""); }

        public static bool Covers(Ref b, Cell x)
        {
            return x.Row >= b.R1 && x.Row <= b.R2 && x.Column >= b.C1 && x.Column <= b.C2 && string.Equals(b.Sheet, x.Sheet.Name, StringComparison.OrdinalIgnoreCase);
        }

        // Drops spaces and sheet-name quotes outside text; used when checking copies.
        public static string Simplify(string f)
        {
            var sb = new StringBuilder(); bool quoted = false;
            foreach (char c in f)
            {
                if (c == '"') quoted = !quoted;
                if (!quoted && (c == '\'' || c == ' ' || c == '\n' || c == '\r' || c == '\t')) continue;
                sb.Append(quoted ? c : char.ToUpperInvariant(c));
            }
            return sb.ToString();
        }
    }

    public class FormulaMap
    {
        class RangeUse { public Ref Ref; public List<Cell> Users = new List<Cell>(); }
        readonly Dictionary<string, List<Cell>> single = new Dictionary<string, List<Cell>>(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, RangeUse> ranges = new Dictionary<string, RangeUse>(StringComparer.OrdinalIgnoreCase);
        readonly ILookup<string, RangeUse> rangesBySheet;
        public bool HasIndirect;

        static string A(string s, int r, int c) { return s + "|" + r + "|" + c; }

        public FormulaMap(Book k)
        {
            foreach (var s in k.Sheets)
                foreach (var h in s.Cells.Values)
                {
                    if (h.Formula == null) continue;
                    bool b;
                    foreach (var reference_ in Formula.Refs(h, out b))
                    {
                        if (reference_.Single)
                        {
                            List<Cell> l; var a = A(reference_.Sheet, reference_.R1, reference_.C1);
                            if (!single.TryGetValue(a, out l)) single[a] = l = new List<Cell>();
                            if (!l.Contains(h)) l.Add(h);
                        }
                        else
                        {
                            RangeUse ar; var a = A(reference_.Sheet, reference_.R1, reference_.C1) + ":" + A("", reference_.R2, reference_.C2);
                            if (!ranges.TryGetValue(a, out ar)) ranges[a] = ar = new RangeUse { Ref = reference_ };
                            if (!ar.Users.Contains(h)) ar.Users.Add(h);
                        }
                    }
                    if (b) HasIndirect = true;
                }
            rangesBySheet = ranges.Values.ToLookup(a => a.Ref.Sheet, StringComparer.OrdinalIgnoreCase);
        }

        // Formula cells that use this cell directly
        public List<Cell> DependentsOf(Cell x)
        {
            var l = new List<Cell>(); List<Cell> t;
            if (single.TryGetValue(A(x.Sheet.Name, x.Row, x.Column), out t)) l.AddRange(t);
            foreach (var a in rangesBySheet[x.Sheet.Name])
                if (Formula.Covers(a.Ref, x)) foreach (var h in a.Users) if (!l.Contains(h)) l.Add(h);
            return l;
        }

        // Follows the chain from a cell to its final results
        public List<Cell> FinalResults(Cell x, int maxWait)
        {
            var seen = new HashSet<Cell> { x }; var queue = new Queue<Cell>(); var last = new List<Cell>();
            queue.Enqueue(x);
            while (queue.Count > 0 && seen.Count < 5000)
            {
                var h = queue.Dequeue(); var k = DependentsOf(h);
                if (k.Count == 0 && h != x) { last.Add(h); if (last.Count >= maxWait) break; }
                foreach (var y in k) if (seen.Add(y)) queue.Enqueue(y);
            }
            return last;
        }
    }
}

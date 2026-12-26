// Recognizes a cell by its identity, not its address, and finds it in another workbook.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SiblingSheets
{
    public static class Unit
    {
        static readonly HashSet<string> known = new HashSet<string>((
            // metric
            "n kn mn kg kgf t ton g gr mg mm cm dm m km mm2 cm2 dm2 m2 km2 mm3 cm3 dm3 m3 mm4 cm4 m4 l ml ha pa kpa mpa gpa bar mbar nm knm mnm kncm tm kgfm nmm " +
            // US and imperial
            "in ft yd mi in2 ft2 yd2 mi2 in3 ft3 yd3 in4 ft4 lb lbf kip oz gal psi ksi psf ksf plf klf pcf kcf ftlb lbft lbin inlb kipft ftkip kipin gpm cfm mph hp btu acre " +
            // currency
            "usd eur gbp jpy inr chf cad aud cny tl " +
            // time and count, English and Turkish
            "h min s day week month year pcs unit person box saat gun hafta ay yil dk dak sn adet ad kisi paket kutu koli " +
            // electrical, thermal and other
            "w kw kwh mw mwh v kv a ma hz khz mhz c f k deg derece rad % ‰ db j kj mj cal kcal kvar kva va rpm").Split(' '));
        static readonly Dictionary<string, string> synonyms = new Dictionary<string, string>
        {
            { "₺", "tl" }, { "try", "tl" }, { "lira", "tl" }, { "turklirasi", "tl" }, { "€", "eur" }, { "euro", "eur" }, { "$", "usd" }, { "us$", "usd" }, { "dolar", "usd" }, { "dollar", "usd" }, { "£", "gbp" }, { "¥", "jpy" }, { "₹", "inr" },
            { "tf", "t" }, { "lt", "l" }, { "yuzde", "%" }, { "percent", "%" }, { "pct", "%" }, { "hr", "h" }, { "hrs", "h" }, { "hour", "h" }, { "hours", "h" }, { "mins", "min" }, { "sec", "s" }, { "days", "day" }, { "weeks", "week" }, { "months", "month" }, { "yr", "year" }, { "yrs", "year" }, { "years", "year" },
            { "lbs", "lb" }, { "kips", "kip" }, { "sqft", "ft2" }, { "sf", "ft2" }, { "sqin", "in2" }, { "sqm", "m2" }, { "cf", "ft3" }, { "cy", "yd3" }, { "pc", "pcs" }, { "ea", "pcs" }, { "each", "pcs" }, { "piece", "pcs" }, { "pieces", "pcs" }, { "units", "unit" }, { "kft", "kipft" }
        };
        public static string Simplify(string s)
        {
            s = (s ?? "").Trim().Trim('(', ')', '[', ']').Trim();
            var sb = new StringBuilder();
            foreach (char c in Text.Fold(s)) if (" .·*^°⋅×-".IndexOf(c) < 0) sb.Append(c);
            return string.Join("/", sb.ToString().Split('/').Select(p => { string o; return synonyms.TryGetValue(p, out o) ? o : p; }).ToArray());
        }
        public static bool IsUnit(string s)
        {
            if (string.IsNullOrWhiteSpace(s) || s.Trim().Length > 14) return false;
            var x = Simplify(s);
            if (x == "" || x == "/") return false;
            return x.Split('/').All(p => known.Contains(p)) || (s.Contains("°") && x.Length <= 1);
        }
        static readonly Regex brackets = new Regex(@"[\(\[]([^\(\)\[\]]{1,14})[\)\]]", RegexOptions.Compiled);
        public static string FromText(string s)
        {
            foreach (Match m in brackets.Matches(s ?? "")) if (IsUnit(m.Groups[1].Value)) return Simplify(m.Groups[1].Value);
            return "";
        }
        public static string StripFromText(string s)
        {
            return brackets.Replace(s ?? "", m => IsUnit(m.Groups[1].Value) ? " " : m.Value);
        }
        public static string FromFormat(string code)
        {
            var section = (code ?? "").Split(';')[0];
            var para = Regex.Match(section, @"\[\$([^\]\-]*)");
            if (para.Success && IsUnit(para.Groups[1].Value)) return Simplify(para.Groups[1].Value);
            foreach (Match m in Regex.Matches(section, "\"([^\"]*)\"")) if (IsUnit(m.Groups[1].Value)) return Simplify(m.Groups[1].Value);
            var plain = Regex.Replace(Regex.Replace(section, "\"[^\"]*\"", ""), @"\[[^\]]*\]|\\.", "");
            if (plain.Contains("%")) return "%";
            if (plain.Contains("₺")) return "tl";
            if (plain.Contains("€")) return "eur";
            if (plain.Contains("£")) return "gbp";
            if (plain.Contains("$")) return "usd";
            if (Regex.IsMatch(plain, "[dmyhs]", RegexOptions.IgnoreCase) && !Regex.IsMatch(plain, "General|Genel|[0#]", RegexOptions.IgnoreCase)) return "date";
            return "";
        }
    }

    public static class Text
    {
        public static string Fold(string s)
        {
            var sb = new StringBuilder();
            foreach (char c in s ?? "")
            {
                switch (c)
                {
                    case 'İ': case 'I': case 'ı': sb.Append('i'); break; // Turkish dotted and dotless i
                    case '²': sb.Append('2'); break;
                    case '³': sb.Append('3'); break;
                    case '⁴': sb.Append('4'); break;
                    case '\u00A0': case '\u202F': sb.Append(' '); break;
                    case 'ß': sb.Append("ss"); break;
                    default: sb.Append(char.ToLowerInvariant(c)); break;
                }
            }
            // drop accents: é -> e, ş -> s, ü -> u
            var plain = new StringBuilder();
            foreach (char c in sb.ToString().Normalize(NormalizationForm.FormD))
                if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark) plain.Append(c);
            return plain.ToString();
        }
        static readonly Regex word = new Regex(@"[\p{L}]+|\d+(?:[\.,]\d+)?", RegexOptions.Compiled);
        static readonly HashSet<string> stopWords = new HashSet<string> { "the", "of", "and", "for", "ve", "ile", "icin", "und", "fur", "der", "die", "das", "de", "la", "et", "y" };
        public static string[] Words(string s)
        {
            return word.Matches(Fold(Unit.StripFromText(s))).Cast<Match>().Select(m => m.Value.Replace(',', '.')).Where(x => !stopWords.Contains(x)).ToArray();
        }
        static bool IsNumber(string s) { return s.Length > 0 && char.IsDigit(s[0]); }

        // 0 to 1. Numbers and short words (min/max) must match exactly.
        public static double Similarity(string a, string b)
        {
            var x = Words(a); var y = Words(b).ToList();
            if (x.Length == 0 && y.Count == 0) return Fold(a).Trim() == Fold(b).Trim() ? 1 : 0;
            if (x.Length == 0 || y.Count == 0) return 0;
            int total = x.Length + y.Count; double score = 0;
            var rx = x.Where(IsNumber).OrderBy(s => s); var ry = y.Where(IsNumber).OrderBy(s => s);
            bool numbersDiffer = !rx.SequenceEqual(ry);
            foreach (var s in x)
            {
                int best = -1; double bestScore = 0;
                for (int i = 0; i < y.Count; i++) { double p = WordScore(s, y[i]); if (p > bestScore) { bestScore = p; best = i; } }
                if (best >= 0 && bestScore > 0) { score += 2 * bestScore; y.RemoveAt(best); }
            }
            double r = score / total;
            return numbersDiffer ? r * 0.5 : r;
        }
        static double WordScore(string a, string b)
        {
            if (a == b) return 1;
            if (IsNumber(a) || IsNumber(b)) return 0;
            string k = a.Length < b.Length ? a : b, u = a.Length < b.Length ? b : a;
            if (k.Length >= 3 && u.StartsWith(k)) return 0.95;            // abbreviation or suffix
            if (k.Length < 5) return 0;
            double l = 1.0 - (double)Distance(a, b) / u.Length;            // typo
            return l >= 0.8 ? l : 0;
        }
        static int Distance(string a, string b)
        {
            var d = new int[a.Length + 1, b.Length + 1];
            for (int i = 0; i <= a.Length; i++) d[i, 0] = i;
            for (int j = 0; j <= b.Length; j++) d[0, j] = j;
            for (int i = 1; i <= a.Length; i++)
                for (int j = 1; j <= b.Length; j++)
                    d[i, j] = Math.Min(Math.Min(d[i - 1, j] + 1, d[i, j - 1] + 1), d[i - 1, j - 1] + (a[i - 1] == b[j - 1] ? 0 : 1));
            return d[a.Length, b.Length];
        }
    }

    public class Identity
    {
        public Cell Cell;
        public string Left = "", Above = "", Section = "", UnitText = "", UnitKey = "";
        public Dictionary<string, List<string>> Patterns = new Dictionary<string, List<string>>(); // formula pattern -> labels of the formula cells
        public int UserCount;

        static bool IsLabel(Cell h) { return h != null && h.Formula == null && h.Text != null && h.Text.Any(char.IsLetter); }

        public static Identity Of(Cell h, bool withFormulas)
        {
            var k = new Identity { Cell = h }; var s = h.Sheet;
            string leftUnit = "";
            // Left: collect text until a number is reached; if there is none, skip numbers and take the first text.
            var parts = new List<string>(); Cell previous = null;
            for (int c = h.Column - 1; c >= 1 && c >= h.Column - 25; c--)
            {
                var x = s.GetMerged(h.Row, c);
                if (x == null || x == previous || x == h) continue;
                previous = x;
                if (IsLabel(x))
                {
                    if (Unit.IsUnit(x.Text) && x.Text.Trim().Length > 1) { if (leftUnit == "") leftUnit = x.Text; continue; }
                    parts.Insert(0, x.Text.Trim());
                }
                else if (x.Number.HasValue && parts.Count > 0) break;
            }
            k.Left = string.Join(" ", parts.ToArray());
            if (k.Left == "" && leftUnit != "") { k.Left = leftUnit; leftUnit = ""; } // "Month | 3": the word is the label, not a unit
            // Right: the unit, otherwise a description
            string right = "";
            for (int c = h.Column + 1; c <= h.Column + 3; c++)
            {
                var x = s.GetMerged(h.Row, c);
                if (x == null || x == h) continue;
                if (x.Text != null && x.Formula == null) right = x.Text.Trim();
                break;
            }
            string unitAbove = "";
            // Above: first text upwards in the same column
            for (int r = h.Row - 1; r >= 1 && r >= h.Row - 200; r--)
            {
                var x = s.GetMerged(r, h.Column);
                if (!IsLabel(x)) continue;
                if (!Unit.IsUnit(x.Text)) { k.Above = x.Text.Trim(); break; }
                if (unitAbove == "") unitAbove = x.Text.Trim();
            }
            if (k.Above == "") k.Above = unitAbove;
            // Section heading: a row above that holds a single text and nothing else
            for (int r = h.Row - 1; r >= 1 && r >= h.Row - 60; r--)
            {
                Cell single = null; int n = 0;
                for (int c = 1; c <= Math.Min(s.LastColumn, 40) && n < 2; c++)
                {
                    var x = s.Get(r, c);
                    if (x == null) continue;
                    n++; single = x;
                }
                if (n == 1 && IsLabel(single)) { k.Section = single.Text.Trim(); break; }
            }
            if (k.Left == "" && right != "" && !Unit.IsUnit(right)) k.Left = right;
            // Unit: cell on the right > brackets in the label > number format > brackets in the column heading
            if (Unit.IsUnit(right)) k.UnitText = right;
            else if (leftUnit != "") k.UnitText = leftUnit;
            else if (Unit.FromText(k.Left) != "") k.UnitText = Unit.FromText(k.Left);
            else if (s.Book.FormatUnit(h) != "") k.UnitText = s.Book.FormatUnit(h);
            else if (Unit.FromText(k.Above) != "") k.UnitText = Unit.FromText(k.Above);
            k.UnitKey = Unit.Simplify(k.UnitText);
            if (s.Book.FormatUnit(h) == "%") { k.UnitKey = "%format"; k.UnitText = "%"; }

            if (withFormulas)
            {
                var users = s.Book.Map.DependentsOf(h);
                k.UserCount = users.Count;
                foreach (var f in users.Take(200))
                {
                    var pattern = Formula.Pattern(f, h); List<string> l;
                    if (!k.Patterns.TryGetValue(pattern, out l)) k.Patterns[pattern] = l = new List<string>();
                    if (l.Count < 5) l.Add(Of(f, false).Left);
                }
            }
            return k;
        }
        public string Label { get { return Left != "" ? Left : Above; } }
    }

    public class Candidate
    {
        public Identity Identity;
        public Cell Cell { get { return Identity.Cell; } }
        public double Score;
        public List<string> Warnings = new List<string>();  // if any, the user is always asked
        public List<string> Matches = new List<string>();
        public double? NewValue;                           // null: the user must type it
        public bool Selected;
        public string Reason
        {
            get
            {
                var a = string.Join("; ", Warnings.ToArray()); var b = string.Join(", ", Matches.ToArray());
                return a + (a != "" && b != "" ? " | " : "") + (b != "" ? "same: " + b : "");
            }
        }
    }

    public enum Status { Strong, Unsure, NotFound, AlreadyNew, Skipped }

    public class FileMatch
    {
        public string FilePath, RelativePath, Note = "", Hash;
        public Status Status;
        public List<Candidate> Candidates = new List<Candidate>();
        public List<ResultPlace> ResultPlaces = new List<ResultPlace>();
        public bool Decided;   // has the user decided about this file
        public bool Approved { get { return Status != Status.Skipped && Candidates.Any(a => a.Selected); } }
    }

    public class ResultSpec
    {
        public Identity Identity; public string Name; public double? Min, Max;
        public string LimitText
        {
            get
            {
                if (Min.HasValue && Max.HasValue) return Util.Fmt(Min.Value) + " - " + Util.Fmt(Max.Value);
                if (Min.HasValue) return "min " + Util.Fmt(Min.Value);
                if (Max.HasValue) return "max " + Util.Fmt(Max.Value);
                return "";
            }
        }
    }
    public class ResultPlace { public ResultSpec Spec; public Cell Cell; public string Note = ""; }

    public static class Matcher
    {
        // Starting weights and limits
        public const double LabelWeight = 40, Ref = 30, UnitWeight = 20, OldValueWeight = 10, StrongLimit = 90, AskLimit = 60, CloseGap = 15;

        // Weighted average; information missing on both sides is left out.
        static double Blend(params object[] u)
        {
            double t = 0, w = 0;
            for (int i = 0; i < u.Length; i += 3)
            {
                double weight = (double)u[i]; string a = (string)u[i + 1], b = (string)u[i + 2];
                if (a == "" && b == "") continue;
                w += weight; t += weight * (a == "" || b == "" ? 0.3 : Text.Similarity(a, b));
            }
            return w == 0 ? 0 : t / w;
        }
        static double LabelSimilarity(Identity a, Identity b)
        {
            bool multi = a.Cell.Sheet.Book.Sheets.Count > 1 && b.Cell.Sheet.Book.Sheets.Count > 1;
            return Blend(0.6, a.Left, b.Left, 0.2, a.Section, b.Section, 0.12, a.Above, b.Above, 0.08, multi ? a.Cell.Sheet.Name : "", multi ? b.Cell.Sheet.Name : "");
        }
        static double PatternSimilarity(string a, string b)
        {
            if (a == b) return 1;
            Func<string, List<string>> p = s => Regex.Matches(s, @"[A-Z\.]+|\d+(\.\d+)?|\[?[#X]\]?|.").Cast<Match>().Select(m => m.Value).ToList();
            var x = p(a); var y = p(b); int n = x.Count + y.Count, o = 0;
            foreach (var t in x) if (y.Remove(t)) o++;
            return 0.8 * 2.0 * o / n;
        }
        static double FormulaSimilarity(Identity a, Identity b)
        {
            if (a.Patterns.Count == 0 && b.Patterns.Count == 0) return 1;
            if (a.Patterns.Count == 0 || b.Patterns.Count == 0) return 0;
            var remaining = b.Patterns.ToList(); double t = 0;
            foreach (var x in a.Patterns)
            {
                int best = -1; double bestScore = 0;
                for (int i = 0; i < remaining.Count; i++)
                {
                    double y = 0;
                    foreach (var p in x.Value) foreach (var q in remaining[i].Value) y = Math.Max(y, p == "" && q == "" ? 1 : Text.Similarity(p, q));
                    double s = 0.6 * PatternSimilarity(x.Key, remaining[i].Key) + 0.4 * y;
                    if (s > bestScore) { bestScore = s; best = i; }
                }
                if (best >= 0) { t += bestScore; remaining.RemoveAt(best); }
            }
            return t / Math.Max(a.Patterns.Count, b.Patterns.Count);
        }

        static Candidate ScoreCell(Identity o, Identity k, double newValue)
        {
            var a = new Candidate { Identity = k };
            double oldValue = o.Cell.Number.Value, v = k.Cell.Number.Value;
            double y = LabelSimilarity(o, k);
            double left = o.Left == "" && k.Left == "" ? Text.Similarity(o.Above, k.Above) : Text.Similarity(o.Left, k.Left);
            if (left >= 0.9) a.Matches.Add("label"); else a.Warnings.Add("Label is different");

            double b = FormulaSimilarity(o, k);
            if (b >= 0.75) { if (o.Patterns.Count > 0) a.Matches.Add("formulas"); }
            else a.Warnings.Add(k.Patterns.Count == 0 ? "No formula uses this cell" : "Used in different formulas");

            double unitScore;
            bool sameUnit = o.UnitKey == k.UnitKey;
            if (sameUnit) { unitScore = 1; if (o.UnitKey != "") a.Matches.Add("unit"); }
            else if (o.UnitKey == "" || k.UnitKey == "") { unitScore = 0.5; a.Warnings.Add("Unit is missing on one side"); }
            else { unitScore = 0; a.Warnings.Add("Different unit (" + OrNone(k.UnitText) + ")"); }

            double oldScore = 0;
            if (Util.Near(oldValue, v)) { oldScore = 1; a.Matches.Add("old value"); }
            else a.Warnings.Add("Old value is different (" + Util.FormatValue(v, k.UnitKey == "%format") + ")");

            if (o.Section != "" && k.Section != "" && Text.Similarity(o.Section, k.Section) < 0.5) a.Warnings.Add("Section heading is different (" + k.Section + ")");

            a.Score = Math.Round(LabelWeight * y + Ref * b + UnitWeight * unitScore + OldValueWeight * oldScore, 1);
            if (left < 0.5) a.Score = Math.Min(a.Score, AskLimit - 5);   // a row whose label does not match can only be a weak candidate

            // Same unit: use the new value. Off by a power of ten: suggest a converted value. Otherwise leave it empty.
            if (sameUnit) a.NewValue = newValue;
            else if (oldScore == 1 && unitScore == 0.5) a.NewValue = newValue;
            else if (oldValue != 0 && v != 0)
            {
                double ratio = v / oldValue, exponent = Math.Round(Math.Log10(Math.Abs(ratio)));
                if (ratio > 0 && exponent != 0 && Math.Abs(exponent) <= 6 && Util.Near(ratio, Math.Pow(10, exponent)))
                {
                    a.NewValue = exponent > 0 ? (double)((decimal)newValue * (decimal)Math.Pow(10, exponent)) : (double)((decimal)newValue / (decimal)Math.Pow(10, -exponent));
                    a.Warnings.Add("New value was converted to this unit, please check");
                }
            }
            return a;
        }
        static string OrNone(string s) { return s == "" ? "none" : s; }

        public static FileMatch Find(Identity o, double newValue, Book k, bool isExample)
        {
            var d = new FileMatch { FilePath = k.FilePath };
            var candidates = new List<Candidate>(); Cell formulaCell = null; double formulaCellScore = 0; Cell textNumber = null;
            foreach (var s in k.Sheets)
                foreach (var h in s.Cells.Values)
                {
                    bool isText = h.Formula == null && h.Text != null && Regex.IsMatch(h.Text.Trim(), @"^%?\d+([\.,]\d+)?%?$");
                    if (!h.Number.HasValue && !isText && h.Formula == null) continue;
                    if (h.IsConstant && k.FormatUnit(h) == "date" && o.UnitKey != "date") continue;
                    var quick = Identity.Of(h, false);
                    double y = LabelSimilarity(o, quick);
                    if (y < 0.45) continue;
                    double left = o.Left == "" && quick.Left == "" ? Text.Similarity(o.Above, quick.Above) : Text.Similarity(o.Left, quick.Left);
                    if (h.Formula != null) { if (left >= 0.9 && y > formulaCellScore) { formulaCellScore = y; formulaCell = h; } continue; }
                    if (isText) { if (left >= 0.9 && textNumber == null) textNumber = h; continue; }
                    candidates.Add(ScoreCell(o, Identity.Of(h, true), newValue));
                }
            candidates = candidates.OrderByDescending(a => a.Score).ToList();

            // The cell the user picked: certain if the file on disk still has it in the same place
            var self = isExample ? candidates.FirstOrDefault(a => a.Cell.FullAddress == o.Cell.FullAddress && a.Score >= StrongLimit && a.Warnings.Count == 0) : null;
            if (self != null)
            {
                self.Score = 100; self.NewValue = newValue; self.Warnings.Clear(); self.Matches.Clear(); self.Matches.Add("the example cell you picked");
                candidates.Remove(self); candidates.Insert(0, self);
                d.Candidates = candidates.Where(a => a.Score >= AskLimit).Take(8).ToList();
                d.Status = Status.Strong; self.Selected = false; d.Note = "Example file";
                return d;
            }

            // A formula next to the same label is never overwritten; the constants that feed it are offered instead.
            string formulaNote = "";
            if (formulaCell != null && (candidates.Count == 0 || candidates[0].Score < StrongLimit))
            {
                formulaNote = "The cell with this label holds a formula, not a constant (" + formulaCell.FullAddress + " = " + formulaCell.Formula + ")";
                bool b;
                foreach (var reference_ in Formula.Refs(formulaCell, out b).Where(x => x.Single))
                {
                    var sy = k.FindSheet(reference_.Sheet); var h = sy == null ? null : sy.Get(reference_.R1, reference_.C1);
                    if (h == null || !h.IsConstant || candidates.Any(a => a.Cell == h)) continue;
                    var a2 = ScoreCell(o, Identity.Of(h, true), newValue);
                    a2.Warnings.Insert(0, formulaCell.Address + " is fed by this cell");
                    if (a2.Score < AskLimit) a2.Score = AskLimit;
                    candidates.Add(a2);
                }
                candidates = candidates.OrderByDescending(a => a.Score).ToList();
            }

            var top = candidates.FirstOrDefault();
            var good = candidates.Where(a => a.Score >= AskLimit).ToList();
            d.Candidates = (good.Count > 0 ? good : candidates.Where(a => a.Score >= 40)).Take(20).ToList();
            if (top == null || top.Score < AskLimit)
            {
                d.Status = Status.NotFound;
                d.Note = formulaNote != "" ? formulaNote
                    : textNumber != null ? "The number is stored as text (" + textNumber.FullAddress + "), so Excel does not treat it as a number"
                    : top == null ? "No similar cell" : "A similar cell exists but its score is low (" + top.Score.ToString("0") + ")";
                return d;
            }
            // Everything matches except that the cell already holds the new value
            if (top.Warnings.Count == 1 && !Util.Near(o.Cell.Number.Value, top.Cell.Number.Value) && top.NewValue.HasValue && Util.Near(top.NewValue.Value, top.Cell.Number.Value)
                && (good.Count < 2 || top.Score - good[1].Score >= CloseGap))
            {
                d.Status = Status.AlreadyNew; d.Note = "This file already has the new value (" + top.Cell.FullAddress + ")";
                return d;
            }
            var notes = new List<string>();
            if (formulaNote != "") notes.Add(formulaNote);
            if (good.Count > 1 && top.Score - good[1].Score < CloseGap) notes.Add("There are " + good.Count(a => top.Score - a.Score < CloseGap) + " close candidates");
            if (k.HasExternalLinks) notes.Add("Linked to other workbooks. Linked values stay as last saved");
            if (k.Map.HasIndirect && top.Identity.Patterns.Count == 0) notes.Add("Uses INDIRECT/OFFSET or table references, so formula links cannot be fully traced");
            notes.AddRange(top.Warnings);
            d.Status = notes.Count == 0 && top.Score >= StrongLimit ? Status.Strong : Status.Unsure;
            d.Note = notes.Count > 0 ? string.Join("; ", notes.ToArray()) : d.Status == Status.Strong ? top.Reason : "Score " + top.Score.ToString("0") + ", below the strong limit";
            return d;
        }

        // Finds a result cell. Returns nothing when unsure rather than showing the wrong result.
        public static ResultPlace FindResult(ResultSpec t, Book k, bool isExample)
        {
            var o = t.Identity;
            if (isExample)
            {
                var os = k.FindSheet(o.Cell.Sheet.Name); var oh = os == null ? null : os.Get(o.Cell.Row, o.Cell.Column);
                if (oh != null && oh.Formula == o.Cell.Formula) return new ResultPlace { Spec = t, Cell = oh };
            }
            string pattern = o.Cell.Formula == null ? "" : Formula.Pattern(o.Cell, null);
            var l = new List<KeyValuePair<double, Cell>>();
            foreach (var s in k.Sheets)
                foreach (var h in s.Cells.Values)
                {
                    if ((h.Formula == null) != (o.Cell.Formula == null)) continue;
                    if (h.Formula == null && !h.Number.HasValue) continue;
                    var x = Identity.Of(h, false);
                    double y = LabelSimilarity(o, x);
                    double left = o.Left == "" && x.Left == "" ? Text.Similarity(o.Above, x.Above) : Text.Similarity(o.Left, x.Left);
                    if (left < 0.85) continue;
                    double p = 55 * y + 30 * (pattern == "" ? 1 : PatternSimilarity(pattern, Formula.Pattern(h, null))) + 15 * (o.UnitKey == x.UnitKey ? 1 : 0);
                    l.Add(new KeyValuePair<double, Cell>(p, h));
                }
            l = l.OrderByDescending(x => x.Key).ToList();
            var r = new ResultPlace { Spec = t };
            if (l.Count == 0 || l[0].Key < 65) r.Note = "Result cell not found";
            else if (l.Count > 1 && l[0].Key - l[1].Key < 5) r.Note = "Result cell is ambiguous (" + l[0].Value.FullAddress + " / " + l[1].Value.FullAddress + ")";
            else r.Cell = l[0].Value;
            return r;
        }
    }
}

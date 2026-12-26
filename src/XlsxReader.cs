// Reads .xlsx files without opening Excel, with read-only access.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace SiblingSheets
{
    public class UnreadableException : Exception { public UnreadableException(string m) : base(m) { } }

    public class Cell
    {
        public Sheet Sheet;
        public int Row, Column, StyleId;
        public string Text;      // if text
        public double? Number;      // if a number (last saved result for formulas)
        public string Formula;     // without the leading '='
        public string Raw;        // for comparison: type + value
        public string Address { get { return Util.Address(Row, Column); } }
        public string FullAddress { get { return Sheet.Name + "!" + Address; } }
        // Keeps only this cell so the whole workbook is not held in memory.
        public Cell Detached() { var h = (Cell)MemberwiseClone(); h.Sheet = new Sheet { Name = Sheet.Name, Protected = Sheet.Protected }; return h; }
        public bool IsConstant { get { return Formula == null && Number.HasValue; } }
    }

    public class Sheet
    {
        public Book Book;
        public string Name;
        public bool Hidden, Protected;
        public int LastRow, LastColumn;
        public Dictionary<long, Cell> Cells = new Dictionary<long, Cell>();
        Dictionary<long, long> merged = new Dictionary<long, long>();

        public static long Key(int r, int c) { return ((long)r << 20) | (uint)c; }

        public Cell Get(int r, int c)
        {
            if (r < 1 || c < 1) return null;
            Cell h;
            return Cells.TryGetValue(Key(r, c), out h) ? h : null;
        }
        // For a cell inside a merged area, returns the top-left cell.
        public Cell GetMerged(int r, int c)
        {
            if (r < 1 || c < 1) return null;
            long a;
            if (merged.TryGetValue(Key(r, c), out a))
            {
                Cell h;
                return Cells.TryGetValue(a, out h) ? h : null;
            }
            return Get(r, c);
        }
        internal void AddMerged(int r1, int c1, int r2, int c2)
        {
            if ((long)(r2 - r1 + 1) * (c2 - c1 + 1) > 20000) return;
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    merged[Key(r, c)] = Key(r1, c1);
        }
    }

    public class Book
    {
        public string FilePath;
        public List<Sheet> Sheets = new List<Sheet>();
        public Dictionary<string, string> Names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public bool HasExternalLinks;
        public List<string> StyleUnits = new List<string>();   // style id -> "%", "date", "usd", "kn" or ""
        FormulaMap map;

        public FormulaMap Map { get { return map ?? (map = new FormulaMap(this)); } }
        public Sheet FindSheet(string name)
        {
            return Sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        }
        public string FormatUnit(Cell h)
        {
            return h.StyleId >= 0 && h.StyleId < StyleUnits.Count ? StyleUnits[h.StyleId] : "";
        }

        static readonly XNamespace N = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly XNamespace P = "http://schemas.openxmlformats.org/package/2006/relationships";

        // Checks the extension and first bytes; returns the reason if the file cannot be processed.
        public static string BlockReason(string path)
        {
            string u = Path.GetExtension(path).ToLowerInvariant();
            if (u == ".xls") return "Old .xls format. Save it as .xlsx in Excel to process it";
            if (u == ".xlsm") return "Macro workbook (.xlsm). This version does not change macro workbooks";
            if (u == ".xlsb") return "Binary .xlsb format. Save it as .xlsx in Excel to process it";
            if (u != ".xlsx") return "Not an Excel file";
            try
            {
                using (var f = Open(path))
                {
                    var b = new byte[4];
                    int n = f.Read(b, 0, 4);
                    if (n == 4 && b[0] == 0xD0 && b[1] == 0xCF) return "Protected with a password to open";
                    if (n < 4 || b[0] != 'P' || b[1] != 'K') return "The file is damaged or not an Excel file";
                }
            }
            catch (Exception e) { return "The file could not be opened: " + e.Message; }
            return null;
        }

        static FileStream Open(string path)
        {
            return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        }

        public static Book Read(string path)
        {
            try
            {
                using (var f = Open(path))
                using (var z = new ZipArchive(f, ZipArchiveMode.Read))
                    return ReadZip(z, path);
            }
            catch (UnreadableException) { throw; }
            catch (Exception e) { throw new UnreadableException("The file is damaged or unreadable (" + e.Message + ")"); }
        }

        static XDocument Xml(ZipArchive z, string name)
        {
            var g = Entry(z, name);
            if (g == null) return null;
            using (var s = g.Open()) return XDocument.Load(s);
        }
        static ZipArchiveEntry Entry(ZipArchive z, string name)
        {
            name = name.TrimStart('/');
            return z.GetEntry(name) ?? z.Entries.FirstOrDefault(e => string.Equals(e.FullName.Replace('\\', '/'), name, StringComparison.OrdinalIgnoreCase));
        }

        static Book ReadZip(ZipArchive z, string path)
        {
            var k = new Book { FilePath = path };
            var wb = Xml(z, "xl/workbook.xml");
            if (wb == null) throw new UnreadableException("There is no workbook inside the file (damaged)");
            if (wb.Root.Name.Namespace != N) throw new UnreadableException("Unsupported .xlsx type (Strict Open XML)");
            var rel = Xml(z, "xl/_rels/workbook.xml.rels");
            if (rel == null) throw new UnreadableException("Internal links are missing (damaged)");
            var target = rel.Root.Elements(P + "Relationship").ToDictionary(e => (string)e.Attribute("Id"), e => (string)e.Attribute("Target"));
            k.HasExternalLinks = z.Entries.Any(e => e.FullName.StartsWith("xl/externalLinks/externalLink", StringComparison.OrdinalIgnoreCase));

            var strings = new List<string>();
            var ss = Xml(z, "xl/sharedStrings.xml");
            if (ss != null)
                foreach (var si in ss.Root.Elements(N + "si")) strings.Add(JoinText(si));

            k.ReadStyles(Xml(z, "xl/styles.xml"));

            var dn = wb.Root.Element(N + "definedNames");
            if (dn != null)
                foreach (var d in dn.Elements(N + "definedName"))
                    if (d.Attribute("localSheetId") == null) k.Names[(string)d.Attribute("name")] = d.Value;

            foreach (var sh in wb.Root.Element(N + "sheets").Elements(N + "sheet"))
            {
                string t;
                if (!target.TryGetValue((string)sh.Attribute(R + "id") ?? "", out t)) continue;
                string name = t.StartsWith("/") ? t : "xl/" + t;
                if (name.IndexOf("worksheets", StringComparison.OrdinalIgnoreCase) < 0) continue; // chart sheet
                var g = Entry(z, name);
                if (g == null) throw new UnreadableException("'" + (string)sh.Attribute("name") + "' sheet is missing from the file (damaged)");
                var s = new Sheet { Book = k, Name = (string)sh.Attribute("name"), Hidden = sh.Attribute("state") != null && (string)sh.Attribute("state") != "visible" };
                using (var st = g.Open()) ReadSheet(st, s, strings);
                k.Sheets.Add(s);
            }
            return k;
        }

        static string JoinText(XElement si)
        {
            var sb = new StringBuilder();
            foreach (var e in si.Elements())
            {
                if (e.Name == N + "t") sb.Append(e.Value);
                else if (e.Name == N + "r") { var t = e.Element(N + "t"); if (t != null) sb.Append(t.Value); }
            }
            return sb.ToString();
        }

        void ReadStyles(XDocument d)
        {
            if (d == null) return;
            var custom_ = new Dictionary<int, string>();
            var nf = d.Root.Element(N + "numFmts");
            if (nf != null)
                foreach (var e in nf.Elements(N + "numFmt")) custom_[(int)e.Attribute("numFmtId")] = (string)e.Attribute("formatCode") ?? "";
            var xfs = d.Root.Element(N + "cellXfs");
            if (xfs == null) return;
            foreach (var x in xfs.Elements(N + "xf"))
            {
                int id = (int?)x.Attribute("numFmtId") ?? 0;
                string code;
                if (id == 9 || id == 10) StyleUnits.Add("%");
                else if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) StyleUnits.Add("date");
                else if (custom_.TryGetValue(id, out code)) StyleUnits.Add(Unit.FromFormat(code));
                else StyleUnits.Add("");
            }
        }

        static void ReadSheet(Stream st, Sheet s, List<string> strings)
        {
            var sharedMaster = new Dictionary<string, Cell>(); // master cell of each shared formula
            var settings = new XmlReaderSettings { IgnoreWhitespace = false, IgnoreComments = true, DtdProcessing = DtdProcessing.Prohibit };
            int row = 0, column = 0;
            using (var r = XmlReader.Create(st, settings))
            {
                while (r.Read())
                {
                    if (r.NodeType != XmlNodeType.Element) continue;
                    switch (r.LocalName)
                    {
                        case "row":
                            var ra = r.GetAttribute("r");
                            row = ra != null ? int.Parse(ra, CultureInfo.InvariantCulture) : row + 1;
                            column = 0;
                            break;
                        case "sheetProtection":
                            var p = r.GetAttribute("sheet");
                            s.Protected = p == "1" || p == "true";
                            break;
                        case "mergeCell":
                            var a = Util.ParseRange(r.GetAttribute("ref"));
                            if (a != null) s.AddMerged(a[0], a[1], a[2], a[3]);
                            break;
                        case "c":
                            var h = new Cell { Sheet = s };
                            var name = r.GetAttribute("r");
                            if (name != null) { var x = Util.ParseRange(name); h.Row = x[0]; h.Column = x[1]; }
                            else { h.Row = row; h.Column = column + 1; }
                            column = h.Column;
                            int style; h.StyleId = int.TryParse(r.GetAttribute("s"), out style) ? style : 0;
                            ReadCell(r, h, strings, sharedMaster);
                            if (h.Raw != null || h.Formula != null)
                            {
                                s.Cells[Sheet.Key(h.Row, h.Column)] = h;
                                if (h.Row > s.LastRow) s.LastRow = h.Row;
                                if (h.Column > s.LastColumn) s.LastColumn = h.Column;
                            }
                            break;
                    }
                }
            }
        }

        static void ReadCell(XmlReader r, Cell h, List<string> strings, Dictionary<string, Cell> sharedMaster)
        {
            string type = r.GetAttribute("t") ?? "n";
            if (r.IsEmptyElement) return;
            string v = null; string inlineText = null;
            int depth = r.Depth;
            r.Read();
            while (!(r.NodeType == XmlNodeType.EndElement && r.Depth == depth))
            {
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "f")
                {
                    string ft = r.GetAttribute("t"), si = r.GetAttribute("si"), r1 = r.GetAttribute("r1"), r2 = r.GetAttribute("r2");
                    string f = r.ReadElementContentAsString();
                    if (ft == "shared" && si != null)
                    {
                        if (f != "") { h.Formula = f; sharedMaster[si] = h; }
                        else
                        {
                            Cell a;
                            if (sharedMaster.TryGetValue(si, out a)) h.Formula = Formula.Shift(a.Formula, h.Row - a.Row, h.Column - a.Column);
                            else h.Formula = "?";
                        }
                    }
                    else if (ft == "dataTable") h.Formula = "TABLE(" + r1 + "," + r2 + ")";
                    else if (ft == "array") h.Formula = f;
                    else h.Formula = f;
                    if (h.Formula == "") h.Formula = null;
                }
                else if (r.NodeType == XmlNodeType.Element && r.LocalName == "v") v = r.ReadElementContentAsString();
                else if (r.NodeType == XmlNodeType.Element && r.LocalName == "is")
                {
                    using (var subfolders = r.ReadSubtree()) { inlineText = JoinText(XElement.Load(subfolders)); }
                    r.Read();
                }
                else r.Read();
            }
            if (inlineText != null) { h.Text = inlineText; h.Raw = "s:" + inlineText; return; }
            if (v == null) return;
            switch (type)
            {
                case "s":
                    int i = int.Parse(v, CultureInfo.InvariantCulture);
                    h.Text = i < strings.Count ? strings[i] : ""; h.Raw = "s:" + h.Text; break;
                case "str": h.Text = v; h.Raw = "s:" + v; break;
                case "b": h.Text = v == "1" ? "TRUE" : "FALSE"; h.Raw = "b:" + v; break;
                case "e": h.Text = v; h.Raw = "e:" + v; break;
                case "d": h.Text = v; h.Raw = "d:" + v; break;
                default:
                    double d;
                    if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) { h.Number = d; h.Raw = "n:" + d.ToString("R", CultureInfo.InvariantCulture); }
                    break;
            }
        }
    }

    public static class Util
    {
        public static CultureInfo Culture = CultureInfo.CurrentCulture; // the Windows regional format; tests replace it

        public static string ColumnName(int c)
        {
            var s = "";
            while (c > 0) { c--; s = (char)('A' + c % 26) + s; c /= 26; }
            return s;
        }
        public static string Address(int r, int c) { return ColumnName(c) + r.ToString(CultureInfo.InvariantCulture); }
        public static int ColumnNumber(string s)
        {
            int n = 0;
            foreach (char ch in s) n = n * 26 + (char.ToUpperInvariant(ch) - 'A' + 1);
            return n;
        }
        static readonly Regex range_ = new Regex(@"^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$", RegexOptions.Compiled);
        public static int[] ParseRange(string a)
        {
            var m = range_.Match(a ?? "");
            if (!m.Success) return null;
            int c1 = ColumnNumber(m.Groups[1].Value), r1 = int.Parse(m.Groups[2].Value);
            int c2 = m.Groups[3].Success ? ColumnNumber(m.Groups[3].Value) : c1, r2 = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : r1;
            return new[] { Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2) };
        }
        public static bool Near(double a, double b)
        {
            return a == b || Math.Abs(a - b) <= 1e-9 * Math.Max(Math.Abs(a), Math.Abs(b));
        }
        public static string Fmt(double d) { return d.ToString("0.##########", Culture); }
        public static string FormatValue(double d, bool percent) { return percent ? FormatPercent(Fmt(Math.Round(d * 100, 10))) : Fmt(d); }
        public static string FormatPercent(string n) { return Culture.NumberFormat.PercentPositivePattern >= 2 ? "%" + n : n + "%"; } // Turkish writes %20

        // Parses the number the user typed. Throws when it is ambiguous; never guesses.
        public static double ParseNumber(string s, bool percentFormatted)
        {
            s = Regex.Replace(s ?? "", @"[\s\u00A0\u202F'\u2019]", "");
            if (s == "") throw new FormatException("Enter the new value.");
            bool percent = s.StartsWith("%") || s.EndsWith("%");
            s = s.Trim('%');
            int dots = s.Count(c => c == '.'), commas = s.Count(c => c == ',');
            if (dots > 0 && commas > 0)
            {   // both present: the last one is the decimal separator
                if (s.LastIndexOf(',') > s.LastIndexOf('.')) s = s.Replace(".", "").Replace(',', '.');
                else s = s.Replace(",", "");
            }
            else if (dots + commas > 1)
            {   // repeated separator: can only be thousands
                if (!Regex.IsMatch(s, @"^-?[1-9]\d{0,2}([.,]\d{3})+$")) throw new FormatException("The number could not be understood.");
                s = s.Replace(".", "").Replace(",", "");
            }
            else if (dots + commas == 1)
            {
                bool local = Culture.NumberFormat.NumberDecimalSeparator == (dots == 1 ? "." : ",");
                if (!local && Regex.IsMatch(s, @"^-?[1-9]\d{0,2}[.,]\d{3}$")) throw new FormatException("'" + s + "' could be read two ways. Enter it without a thousands separator.");
                s = s.Replace(',', '.');
            }
            double d;
            if (!double.TryParse(s, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out d) || double.IsInfinity(d))
                throw new FormatException("This is not a number.");
            if (percent && !percentFormatted) throw new FormatException("This cell is not formatted as a percentage. Enter the value as shown in the cell, without a % sign.");
            if (percentFormatted && (percent || Math.Abs(d) >= 1)) d = (double)((decimal)d / 100m); // same as Excel itself
            return d;
        }
    }
}

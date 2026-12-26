// Usage: Tests <data folder> [path to libreoffice.py]
// With the second argument the copies are also written, recalculated with LibreOffice and checked (Linux).
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using SiblingSheets;

class LibreOffice : ICalculator
{
    readonly Process p;
    public LibreOffice(string script) { p = Process.Start(new ProcessStartInfo("/usr/bin/python3", "\"" + script + "\"") { RedirectStandardInput = true, RedirectStandardOutput = true, UseShellExecute = false }); }
    static string Quote(string s)
    {
        var b = new StringBuilder("\"");
        foreach (char c in s) if (c < 128 && c != '"' && c != '\\') b.Append(c); else b.AppendFormat("\\u{0:x4}", (int)c);
        return b + "\"";
    }
    static object[] Values(string s)
    {
        return Regex.Matches(s, "\"((?:[^\"\\\\]|\\\\.)*)\"|-?[\\d\\.eE+-]+").Cast<Match>().Select(m => m.Value[0] == '"' ? (object)Regex.Unescape(m.Groups[1].Value) : double.Parse(m.Value, CultureInfo.InvariantCulture)).ToArray();
    }
    public CalcResult Recalculate(string copy, List<CellWrite> writes, List<Place> results)
    {
        p.StandardInput.WriteLine("{\"path\":" + Quote(copy) + ",\"write\":[" + string.Join(",", writes.Select(a => "[" + Quote(a.Sheet) + "," + a.Row + "," + a.Column + "," + a.Value.ToString("R", CultureInfo.InvariantCulture) + "]")) +
            "],\"read\":[" + string.Join(",", results.Select(a => "[" + Quote(a.Sheet) + "," + a.Row + "," + a.Column + "]")) + "]}");
        p.StandardInput.Flush();
        var line = p.StandardOutput.ReadLine(); var m = Regex.Match(line, "\\{\"old\": \\[(.*)\\], \"new\": \\[(.*)\\]\\}");
        if (!m.Success) throw new Exception(line);
        return new CalcResult { Old = Values(m.Groups[1].Value), New = Values(m.Groups[2].Value) };
    }
    public void Dispose() { p.StandardInput.Close(); p.WaitForExit(8000); }
}

static class Tests
{
    static int failed, total;
    static void Eq(string name, object a, object b) { total++; if (!Equals(a, b)) { failed++; Console.WriteLine("FAILED " + name + ": " + a + " != " + b); } }
    static string Parse(string s, bool percent) { try { return Util.ParseNumber(s, percent).ToString("R", CultureInfo.InvariantCulture); } catch (FormatException) { return "error"; } }

    static void Numbers()
    {
        Util.Culture = CultureInfo.GetCultureInfo("en-US");
        Eq("en 0.20", Parse("0.20", false), "0.2"); Eq("en 0,20", Parse("0,20", false), "0.2"); Eq("en 1.250", Parse("1.250", false), "1.25"); Eq("en 1,250", Parse("1,250", false), "error");
        Eq("en 1,250.5", Parse("1,250.5", false), "1250.5"); Eq("en 1,250,000", Parse("1,250,000", false), "1250000"); Eq("en 20%", Parse("20%", true), "0.2"); Eq("en 20", Parse("20", true), "0.2");
        Eq("en 0.2 percent", Parse("0.2", true), "0.2"); Eq("20% in plain cell", Parse("20%", false), "error"); Eq("abc", Parse("abc", false), "error"); Eq("empty", Parse("", false), "error"); Eq("-3.5", Parse("-3.5", false), "-3.5"); Eq("1,2,3", Parse("1,2,3", false), "error");
        Eq("en percent text", Util.FormatValue(0.2, true), "20%");
        Util.Culture = CultureInfo.GetCultureInfo("tr-TR");
        Eq("tr 1,250", Parse("1,250", false), "1.25"); Eq("tr 1.250", Parse("1.250", false), "error"); Eq("tr 1.250,5", Parse("1.250,5", false), "1250.5"); Eq("tr 0.20", Parse("0.20", false), "0.2"); Eq("tr %20", Parse("%20", true), "0.2");
        Util.Culture = CultureInfo.GetCultureInfo("en-US");
    }

    static void LabelsAndUnits()
    {
        Eq("min/max", Text.Similarity("min reinforcement ratio", "max reinforcement ratio") < 0.9, true); Eq("floor 1/2", Text.Similarity("Floor 1 load", "Floor 2 load") < 0.6, true);
        Eq("unit in label", Text.Similarity("LIVE LOAD (kN/m²)", "live load"), 1.0); Eq("accents", Text.Similarity("Sécurité", "SECURITE"), 1.0); Eq("Turkish i", Text.Similarity("BİRİM FİYAT", "birim fiyat"), 1.0);
        Eq("Cyrillic", Text.Similarity("Полезная нагрузка", "полезная нагрузка"), 1.0); Eq("Japanese", Text.Similarity("積載荷重", "固定荷重") < 0.9, true);
        Eq("kN/m2", Unit.Simplify("kN/m²"), Unit.Simplify("KN/m2")); Eq("lbs/ft²", Unit.Simplify("lbs/ft²"), "lb/ft2"); Eq("psf", Unit.IsUnit("psf"), true); Eq("$/hr", Unit.Simplify("$/hr"), "usd/h"); Eq("Span", Unit.IsUnit("Span"), false);
        Eq("format TL", Unit.FromFormat("#,##0.00\\ \"TL\""), "tl"); Eq("format €", Unit.FromFormat("[$€-407] #,##0.00"), "eur"); Eq("format %", Unit.FromFormat("0.00%"), "%"); Eq("format date", Unit.FromFormat("dd/mm/yyyy"), "date");
        Eq("shift", Formula.Shift("SUM($A1:B$2)+LOG10(C3)&\"A1\"+'My b'!D4", 2, 1), "SUM($A3:C$2)+LOG10(D5)&\"A1\"+'My b'!E6");
    }

    static void PercentAndAudit(string data)
    {
        var o = Book.Read(data + "/tax/0 example.xlsx"); var id = Identity.Of(o.Sheets[0].Get(2, 2), true);
        var d = Directory.GetFiles(data + "/tax").OrderBy(x => x, StringComparer.Ordinal).Select(f => Matcher.Find(id, 0.20, Book.Read(f), false)).ToArray();
        Eq("tax statuses", string.Join(",", d.Select(x => x.Status.ToString())), "Strong,Strong,Unsure,Unsure,Unsure,AlreadyNew");
        Eq("tax shifted", d[1].Candidates[0].Cell.FullAddress, "Invoice!B5"); Eq("tax conversion", d[2].Candidates[0].NewValue, 20.0);
        var p = Book.Read(data + "/shared formula.xlsx"); Eq("shared formula", p.Sheets[0].Get(4, 2).Formula, "A4*$D$1"); Eq("shared links", p.Map.DependentsOf(p.Sheets[0].Get(1, 4)).Count, 3);
        var z = Processor.Compare(o, Book.Read(data + "/tampered copy.xlsx"), new List<CellWrite> { new CellWrite { Sheet = "Invoice", Row = 2, Column = 2, Value = 0.2 } });
        Eq("tampered copy is caught", string.Join(",", z), "Invoice!B1,Invoice!B4");
    }

    static void Matching(string data, string set, string example, Dictionary<string, string[]> truth, string office)
    {
        var book = Book.Read(data + "/" + set + "/" + example); var at = truth[set + "/" + example][1].Split('!'); var xy = Util.ParseRange(at[1]); var sheet = book.FindSheet(at[0]);
        var job = new Job { ExamplePath = book.FilePath, ExampleOriginalPath = book.FilePath, Folder = data + "/" + set, Example = Identity.Of(sheet.Get(xy[0], xy[1]), true), NewValue = 5 };
        foreach (var h in sheet.Cells.Values.Where(h => h.Formula != null)) { var k = Identity.Of(h, false); job.Results.Add(new ResultSpec { Identity = k, Name = k.Label }); }
        Processor.Scan(job, (a, b, c) => { }, () => false);
        int wrong = 0, wanted = 0, found = 0, noResult = 0;
        Func<FileMatch, string[]> T = d => truth[set + "/" + d.RelativePath.Replace('\\', '/')];
        foreach (var d in job.Files)
        {
            var t = T(d); string top = d.Candidates.Count > 0 ? d.Candidates[0].Cell.FullAddress : null;
            if (d.Status == Status.Strong && top != t[1]) { wrong++; Console.WriteLine("WRONG STRONG MATCH " + d.RelativePath + " " + top); }
            if (t[1] != null) { wanted++; if (d.Status == Status.AlreadyNew || d.Candidates.Any(a => a.Cell.FullAddress == t[1])) found++; else Console.WriteLine("MISSED " + set + "/" + d.RelativePath + " " + d.Note); }
            if (t[0] != "") Eq(d.RelativePath + " status " + d.Status, t[0].Split(' ').Contains(d.Status.ToString()), true);
            noResult += d.ResultPlaces.Count(r => r.Cell == null);
        }
        Func<Status, int> n = s => job.Files.Count(d => d.Status == s);
        Console.WriteLine("{0}: {1} files | strong {2} (wrong {3}) | unsure {4} | not found {5} | already new {6} | cannot be processed {7} | right cell offered {8} of {9} | result cells left blank {10}", set, job.Files.Count, n(Status.Strong), wrong, n(Status.Unsure), n(Status.NotFound), n(Status.AlreadyNew), n(Status.Skipped), found, wanted, noResult);
        Eq(set + " wrong strong", wrong, 0); Eq(set + " found", found, wanted);
        if (office == null) return;
        foreach (var d in job.Files) foreach (var a in d.Candidates.Where(a => a.Cell.FullAddress == T(d)[1])) { a.Selected = true; if (!a.NewValue.HasValue) a.NewValue = 5; }
        using (var calc = new LibreOffice(office))
        {
            var r = Processor.Apply(job, calc, (a, b, c) => { }, () => false);
            Console.WriteLine("  copies {0} | unexpected differences {1} | failed {2} | {3}", r.Processed, r.Untrusted, r.Failed, r.File);
            Eq(set + " unexpected differences", r.Untrusted, 0); Eq(set + " failed", r.Failed, 0); Eq(set + " originals unchanged", r.OriginalsUnchanged, true);
        }
    }

    static int Main(string[] a)
    {
        Console.OutputEncoding = new UTF8Encoding(false); var truth = new Dictionary<string, string[]>();
        foreach (Match m in Regex.Matches(File.ReadAllText(a[0] + "/truth.json"), "\"([^\"]+)\": \\{\"expect\": \"([^\"]*)\", \"cell\": (?:null|\"([^\"]*)\")\\}")) truth[m.Groups[1].Value] = new[] { m.Groups[2].Value, m.Groups[3].Success ? m.Groups[3].Value : null };
        var office = a.Length > 1 ? a[1] : null;
        Numbers(); LabelsAndUnits(); PercentAndAudit(a[0]); Matching(a[0], "traps", "00 example.xlsx", truth, office);
        foreach (var lang in new[] { "en", "tr", "de" }) Matching(a[0], lang, "example.xlsx", truth, office);
        Console.WriteLine(total + " checks, " + failed + " failed"); return failed == 0 ? 0 : 1;
    }
}

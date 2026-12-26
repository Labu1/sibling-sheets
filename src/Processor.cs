// Scanning, writing to copies, checking and reporting.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace SiblingSheets
{
    public class CellWrite { public string Sheet; public int Row, Column; public double Value; }
    public class Place { public string Sheet; public int Row, Column; }
    public class CalcResult
    {
        public object[] Old, New;          // result cells: double, string or null
        public int ChangedCells, NewErrors;
        public string FirstNewError = "";
    }
    // Whatever does the calculation: Excel in real use, LibreOffice in tests.
    public interface ICalculator : IDisposable { CalcResult Recalculate(string copy, List<CellWrite> writes, List<Place> results); }

    public class Job
    {
        public string ExamplePath, ExampleOriginalPath, Folder; public bool Subfolders = true;
        public Identity Example; public double NewValue;
        public List<ResultSpec> Results = new List<ResultSpec>();
        public List<FileMatch> Files = new List<FileMatch>();
    }

    public class ResultRow { public string File, Result, Cell, Limit = "", Status = "", Note = ""; public object Old, New; public double? Diff, Percent; public int Severity; }
    public class LogRow { public string File, Cell, Label, ApprovedBy; public double Old, New; public DateTime Time; public string Reason, Audit; }
    public class Report
    {
        public string Folder, File;
        public List<ResultRow> Results = new List<ResultRow>();
        public List<string[]> Skipped = new List<string[]>();
        public List<LogRow> Log = new List<LogRow>();
        public int Processed, Untrusted, Failed, LimitBreaches; public bool OriginalsUnchanged = true; public bool Stopped;
    }

    public static class Processor
    {
        public const string CopySuffix = " - changed copies ";
        static readonly string[] extensions = { ".xlsx", ".xlsm", ".xls", ".xlsb" };

        public static string Fingerprint(string path)
        {
            using (var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var s = SHA256.Create()) return BitConverter.ToString(s.ComputeHash(f)).Replace("-", "");
        }

        static IEnumerable<string> ListFiles(string folderPath, bool subfolders, List<string> unreadable)
        {
            string[] ds = new string[0], ks = new string[0];
            try { ds = Directory.GetFiles(folderPath); if (subfolders) ks = Directory.GetDirectories(folderPath); }
            catch (Exception) { unreadable.Add(folderPath); }
            foreach (var d in ds.OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase))
                if (!Path.GetFileName(d).StartsWith("~$") && extensions.Contains(Path.GetExtension(d).ToLowerInvariant())) yield return d;
            foreach (var k in ks.OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase))
                if (Path.GetFileName(k).IndexOf(CopySuffix, StringComparison.OrdinalIgnoreCase) < 0)
                    foreach (var d in ListFiles(k, true, unreadable)) yield return d;
        }

        static string RelativePath(string root, string path)
        {
            root = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            path = Path.GetFullPath(path);
            return path.StartsWith(root, StringComparison.OrdinalIgnoreCase) ? path.Substring(root.Length) : Path.GetFileName(path);
        }

        public static void Scan(Job job, Action<int, int, string> progress, Func<bool> stop)
        {
            job.Files.Clear();
            var unreadable = new List<string>();
            var l = ListFiles(job.Folder, job.Subfolders, unreadable).ToList();
            for (int i = 0; i < l.Count && !stop(); i++)
            {
                progress(i, l.Count, Path.GetFileName(l[i]));
                bool isExample = job.ExampleOriginalPath != null && string.Equals(Path.GetFullPath(l[i]), Path.GetFullPath(job.ExampleOriginalPath), StringComparison.OrdinalIgnoreCase);
                FileMatch d;
                try
                {
                    var block = Book.BlockReason(l[i]);
                    if (block != null) throw new UnreadableException(block);
                    var pi = Fingerprint(l[i]);
                    var k = Book.Read(l[i]);
                    d = Matcher.Find(job.Example, job.NewValue, k, isExample);
                    d.Hash = pi;
                    if (d.Candidates.Count > 0) foreach (var t in job.Results) d.ResultPlaces.Add(Matcher.FindResult(t, k, isExample));
                    foreach (var a in d.Candidates) a.Identity.Cell = a.Cell.Detached();
                    foreach (var y in d.ResultPlaces) if (y.Cell != null) y.Cell = y.Cell.Detached();
                }
                catch (Exception e)
                {
                    d = new FileMatch { Status = Status.Skipped, Note = e is UnreadableException ? e.Message : "Unexpected error: " + e.Message };
                }
                d.FilePath = l[i]; d.RelativePath = RelativePath(job.Folder, l[i]);
                job.Files.Add(d);
            }
            foreach (var k in unreadable) job.Files.Add(new FileMatch { FilePath = k, RelativePath = RelativePath(job.Folder, k), Status = Status.Skipped, Note = "No permission to read this folder" });
            progress(l.Count, l.Count, "");
        }

        // Lists constants and formulas that changed in the copy, other than the approved cells.
        public static List<string> Compare(Book a, Book b, List<CellWrite> allowedWrites)
        {
            var f = new List<string>();
            foreach (var s in a.Sheets)
            {
                var t = b.FindSheet(s.Name);
                if (t == null) { f.Add(s.Name + " sheet is missing"); continue; }
                foreach (var an in s.Cells.Keys.Union(t.Cells.Keys))
                {
                    Cell x, y; s.Cells.TryGetValue(an, out x); t.Cells.TryGetValue(an, out y);
                    var h = x ?? y;
                    var allowed = allowedWrites.FirstOrDefault(z => z.Row == h.Row && z.Column == h.Column && string.Equals(z.Sheet, s.Name, StringComparison.OrdinalIgnoreCase));
                    if (allowed != null)
                    {
                        if (y == null || !y.IsConstant || !Util.Near(y.Number.Value, allowed.Value)) f.Add(h.FullAddress + " did not receive the new value");
                        continue;
                    }
                    if (!Same(x, y)) f.Add(h.FullAddress);
                    if (f.Count > 20) return f;
                }
            }
            return f;
        }
        static bool Same(Cell x, Cell y)
        {
            string fx = x == null ? null : x.Formula, fy = y == null ? null : y.Formula;
            if (fx != null || fy != null)
                return fx != null && fy != null && (fx == "?" || Formula.Simplify(fx) == Formula.Simplify(fy)); // same formula: a different result is expected
            if (x != null && y != null && x.Number.HasValue && y.Number.HasValue) return Util.Near(x.Number.Value, y.Number.Value);
            string hx = x == null ? "" : x.Raw ?? "", hy = y == null ? "" : y.Raw ?? "";
            if (hx == "s:") hx = ""; if (hy == "s:") hy = "";
            return hx.Replace("\r", "").Replace("_x000D_", "") == hy.Replace("\r", "").Replace("_x000D_", "");
        }

        public static Report Apply(Job job, ICalculator calculator, Action<int, int, string> progress, Func<bool> stop)
        {
            var r = new Report(); var now = DateTime.Now;
            string root = Path.GetFullPath(job.Folder).TrimEnd('\\', '/');
            string parent = Path.GetDirectoryName(root), name = Path.GetFileName(root);
            if (string.IsNullOrEmpty(parent)) { parent = root; name = "Copies"; }
            string basePath = Path.Combine(parent, name + CopySuffix + now.ToString("yyyy-MM-dd HHmm")); r.Folder = basePath;
            for (int n = 2; Directory.Exists(r.Folder); n++) r.Folder = basePath + " (" + n + ")";
            Directory.CreateDirectory(r.Folder);

            var jobs = job.Files.Where(d => d.Approved).ToList();
            for (int i = 0; i < jobs.Count; i++)
            {
                var d = jobs[i];
                if (stop()) { r.Stopped = true; r.Skipped.Add(new[] { d.RelativePath, "Not done", "The work was stopped before this file" }); continue; }
                progress(i, jobs.Count, d.RelativePath);
                var selected = d.Candidates.Where(a => a.Selected).ToList();
                var writes = selected.Select(a => new CellWrite { Sheet = a.Cell.Sheet.Name, Row = a.Cell.Row, Column = a.Cell.Column, Value = a.NewValue.Value }).ToList();
                var places = d.ResultPlaces.Where(s => s.Cell != null).ToList();
                string copy = Path.Combine(r.Folder, d.RelativePath);
                try
                {
                    if (selected.Any(a => !a.Cell.IsConstant)) throw new InvalidOperationException("A cell with a formula is never overwritten");
                    if (Fingerprint(d.FilePath) != d.Hash) throw new InvalidOperationException("The file changed after the scan. Scan again");
                    Directory.CreateDirectory(Path.GetDirectoryName(copy));
                    File.Copy(d.FilePath, copy, false);
                    File.SetAttributes(copy, FileAttributes.Normal);
                    var h = calculator.Recalculate(copy, writes, places.Select(s => new Place { Sheet = s.Cell.Sheet.Name, Row = s.Cell.Row, Column = s.Cell.Column }).ToList());
                    var diffs = Compare(Book.Read(d.FilePath), Book.Read(copy), writes);
                    string audit = diffs.Count == 0 ? "OK" : "DO NOT TRUST: unexpected difference in " + string.Join(", ", diffs.Take(5).ToArray());
                    if (diffs.Count > 0) r.Untrusted++;
                    r.Processed++;
                    foreach (var a in selected)
                        r.Log.Add(new LogRow { File = d.RelativePath, Cell = a.Cell.FullAddress, Label = a.Identity.Label, Old = a.Cell.Number.Value, New = a.NewValue.Value, ApprovedBy = Environment.UserName, Time = now, Reason = "Score " + a.Score.ToString("0") + (a.Reason != "" ? " | " + a.Reason : ""), Audit = audit });
                    string not = (diffs.Count > 0 ? audit + ". " : "") + (h.NewErrors > 0 ? h.NewErrors + " cells now show an error (" + h.FirstNewError + "). " : "");
                    int j = 0;
                    foreach (var s in places) { r.Results.Add(Row(d.RelativePath, s, h.Old[j], h.New[j], not)); j++; }
                    foreach (var s in d.ResultPlaces.Where(x => x.Cell == null)) r.Results.Add(new ResultRow { File = d.RelativePath, Result = s.Spec.Name, Cell = "", Status = "Not checked", Note = not + s.Note, Severity = 2 });
                    if (d.ResultPlaces.Count == 0) r.Results.Add(new ResultRow { File = d.RelativePath, Result = "(no result selected)", Cell = "", Status = h.ChangedCells + " cells changed", Note = not, Severity = not != "" ? 3 : 0 });
                }
                catch (Exception e)
                {
                    r.Failed++;
                    r.Skipped.Add(new[] { d.RelativePath, "Error", e.Message });
                    try { if (File.Exists(copy)) File.Delete(copy); } catch { r.Skipped.Add(new[] { d.RelativePath, "Warning", "An unfinished copy could not be deleted, do not use it: " + copy }); }
                }
            }
            foreach (var d in job.Files.Where(x => !x.Approved))
                r.Skipped.Add(new[] { d.RelativePath, d.Status == Status.Skipped ? "Cannot be processed" : d.Status == Status.AlreadyNew ? "Not needed" : d.Status == Status.NotFound ? "Not found" : "Not approved", d.Note });
            foreach (var d in job.Files.Where(x => x.Hash != null))
            {
                bool same; try { same = Fingerprint(d.FilePath) == d.Hash; } catch { same = false; }
                if (!same) { r.OriginalsUnchanged = false; r.Skipped.Add(new[] { d.RelativePath, "WARNING", "The original changed or became unreadable during the work. Someone may have saved it" }); }
            }
            r.LimitBreaches = r.Results.Count(s => s.Severity == 4);
            r.Results = r.Results.OrderByDescending(s => s.Severity).ThenByDescending(s => Math.Abs(s.Percent ?? 0)).ToList();
            r.File = Path.Combine(r.Folder, "Results.xlsx");
            ReportWriter.Write(r.File, job, r);
            progress(jobs.Count, jobs.Count, "");
            return r;
        }

        static bool Exceeds(ResultSpec t, double v)
        {
            return (t.Max.HasValue && v > t.Max.Value && !Util.Near(v, t.Max.Value)) || (t.Min.HasValue && v < t.Min.Value && !Util.Near(v, t.Min.Value));
        }
        static ResultRow Row(string file, ResultPlace s, object oldValue, object newValue, string not)
        {
            var x = new ResultRow { File = file, Result = s.Spec.Name, Cell = s.Cell.FullAddress, Old = oldValue, New = newValue, Note = not, Limit = s.Spec.LimitText };
            if (oldValue is double && newValue is double)
            {
                double e = (double)oldValue, y = (double)newValue;
                x.Diff = y - e; if (e != 0) x.Percent = (y - e) / Math.Abs(e);
                if (x.Limit != "")
                {
                    bool a = Exceeds(s.Spec, e), b = Exceeds(s.Spec, y);
                    x.Status = !a && b ? "NOW EXCEEDS LIMIT" : a && b ? "Already exceeded limit" : a ? "Now within limit" : "Within limit";
                    x.Severity = !a && b ? 4 : a && b ? 2 : 0;
                }
                else x.Status = Util.Near(e, y) ? "Unchanged" : "Changed";
            }
            else
            {
                bool same = Equals(oldValue, newValue);
                x.Status = same ? "Unchanged" : "RESULT CHANGED"; x.Severity = same ? 0 : 3;
                if (x.Limit != "") { x.Severity = 3; x.Note = (not + "Limit not checked because the result is not a number").Trim(); }
            }
            if (not != "" && x.Severity < 3) x.Severity = 3;
            return x;
        }
    }
}

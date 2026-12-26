// Writes the results as an .xlsx workbook with three sheets.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security;
using System.Text;

namespace SiblingSheets
{
    static class ReportWriter
    {
        // styles: 0 plain, 1 heading, 2 number, 3 percent, 4 red text, 5 red number, 6 red percent, 7 date, 8 yellow text, 9 yellow number, 10 yellow percent
        const string StyleId = "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"#,##0.####\"/><numFmt numFmtId=\"165\" formatCode=\"dd.mm.yyyy hh:mm\"/></numFmts>" +
            "<fonts count=\"3\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><color rgb=\"FF9C0006\"/><name val=\"Calibri\"/></font></fonts>" +
            "<fills count=\"5\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F4E45\"/></patternFill></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFFC7CE\"/></patternFill></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFFF2CC\"/></patternFill></fill></fills>" +
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>";
        static string Xf(int nf, int font, int fill, bool wrap)
        {
            return "<xf numFmtId=\"" + nf + "\" fontId=\"" + font + "\" fillId=\"" + fill + "\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyAlignment=\"1\"><alignment vertical=\"top\"" + (wrap ? " wrapText=\"1\"" : "") + "/></xf>";
        }

        class S { public object V; public int St; public S(object v, int st) { V = v; St = st; } }

        public static void Write(string path, Job job, Report r)
        {
            var s1 = new List<S[]>();
            foreach (var x in r.Results)
            {
                int k = x.Severity == 4 ? 4 : x.Severity >= 2 ? 8 : 0, sy = k == 4 ? 5 : k == 8 ? 9 : 2, yz = k == 4 ? 6 : k == 8 ? 10 : 3;
                s1.Add(new[] { new S(x.File, k), new S(x.Result, k), new S(x.Cell, k), new S(x.Old, sy), new S(x.New, sy), new S(x.Diff, sy), new S(x.Percent, yz), new S(x.Limit, k), new S(x.Status, k), new S(x.Note.Trim(), k) });
            }
            var s2 = r.Skipped.Select(a => a.Select(v => new S(v, a[1] == "Error" || a[1].StartsWith("W") ? 8 : 0)).ToArray()).ToList();
            var s3 = r.Log.Select(x => { int k = x.Audit == "OK" ? 0 : 4; return new[] { new S(x.File, k), new S(x.Cell, k), new S(x.Label, k), new S(x.Old, 2), new S(x.New, 2), new S(x.ApprovedBy, k), new S(x.Time, 7), new S(x.Audit, k), new S(x.Reason, k) }; }).ToList();

            using (var f = new FileStream(path, FileMode.CreateNew))
            using (var z = new ZipArchive(f, ZipArchiveMode.Create))
            {
                const string M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", RR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", PK = "http://schemas.openxmlformats.org/package/2006/";
                string[] name = { "Results", "Skipped files", "Change log" };
                Put(z, "[Content_Types].xml", "<Types xmlns=\"" + PK + "content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                    string.Concat(name.Select((a, i) => "<Override PartName=\"/xl/worksheets/sheet" + (i + 1) + ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>").ToArray()) + "</Types>");
                Put(z, "_rels/.rels", "<Relationships xmlns=\"" + PK + "relationships\"><Relationship Id=\"rId1\" Type=\"" + RR + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Put(z, "xl/workbook.xml", "<workbook xmlns=\"" + M + "\" xmlns:r=\"" + RR + "\"><sheets>" + string.Concat(name.Select((a, i) => "<sheet name=\"" + a + "\" sheetId=\"" + (i + 1) + "\" r:id=\"rId" + (i + 1) + "\"/>").ToArray()) + "</sheets></workbook>");
                Put(z, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"" + PK + "relationships\">" + string.Concat(name.Select((a, i) => "<Relationship Id=\"rId" + (i + 1) + "\" Type=\"" + RR + "/worksheet\" Target=\"worksheets/sheet" + (i + 1) + ".xml\"/>").ToArray()) + "<Relationship Id=\"rId9\" Type=\"" + RR + "/styles\" Target=\"styles.xml\"/></Relationships>");
                var xf = new[] { Xf(0, 0, 0, true), Xf(0, 1, 2, true), Xf(164, 0, 0, false), Xf(10, 0, 0, false), Xf(0, 2, 3, true), Xf(164, 2, 3, false), Xf(10, 2, 3, false), Xf(165, 0, 0, false), Xf(0, 0, 4, true), Xf(164, 0, 4, false), Xf(10, 0, 4, false) };
                Put(z, "xl/styles.xml", StyleId + "<cellXfs count=\"" + xf.Length + "\">" + string.Concat(xf) + "</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
                Sheet(z, 1, new[] { "File", "Result", "Cell", "Old result", "New result", "Change", "Change %", "Limit", "Status", "Note" }, new[] { 38, 28, 16, 14, 14, 13, 10, 13, 22, 50 }, s1);
                Sheet(z, 2, new[] { "File", "Status", "Reason" }, new[] { 45, 16, 90 }, s2);
                Sheet(z, 3, new[] { "File", "Cell", "Label", "Old value", "New value", "Approved by", "Time", "Copy check", "Match reason" }, new[] { 38, 16, 28, 12, 12, 14, 17, 22, 70 }, s3);
            }
        }

        static void Put(ZipArchive z, string name, string content)
        {
            using (var w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false))) { w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"); w.Write(content); }
        }
        static string Clean(string s) { return SecurityElement.Escape(new string((s ?? "").Where(c => c >= ' ' || c == '\n' || c == '\t').ToArray())); }

        static void Sheet(ZipArchive z, int no, string[] title, int[] best, List<S[]> rows)
        {
            var sb = new StringBuilder("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetViews><sheetView workbookViewId=\"0\"" + (no == 1 ? " tabSelected=\"1\"" : "") + "><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews><cols>");
            for (int i = 0; i < best.Length; i++) sb.Append("<col min=\"" + (i + 1) + "\" max=\"" + (i + 1) + "\" width=\"" + best[i] + "\" customWidth=\"1\"/>");
            sb.Append("</cols><sheetData>");
            var all = new List<S[]> { title.Select(b => new S(b, 1)).ToArray() }; all.AddRange(rows);
            for (int r = 0; r < all.Count; r++)
            {
                sb.Append("<row r=\"" + (r + 1) + "\">");
                for (int c = 0; c < all[r].Length; c++)
                {
                    var h = all[r][c]; string a = "<c r=\"" + Util.Address(r + 1, c + 1) + "\" s=\"" + h.St + "\"";
                    if (h.V == null || (h.V as string) == "") sb.Append(a + "/>");
                    else if (h.V is DateTime) sb.Append(a + "><v>" + ((DateTime)h.V).ToOADate().ToString("R", CultureInfo.InvariantCulture) + "</v></c>");
                    else if (h.V is double) sb.Append(a + "><v>" + ((double)h.V).ToString("R", CultureInfo.InvariantCulture) + "</v></c>");
                    else sb.Append(a + " t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Clean(h.V.ToString()) + "</t></is></c>");
                }
                sb.Append("</row>");
            }
            sb.Append("</sheetData><autoFilter ref=\"A1:" + Util.Address(Math.Max(1, all.Count), title.Length) + "\"/></worksheet>");
            Put(z, "xl/worksheets/sheet" + no + ".xml", sb.ToString());
        }
    }
}

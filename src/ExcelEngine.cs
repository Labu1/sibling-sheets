// Opens copies in a separate hidden Excel, recalculates, writes and saves them.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;

namespace SiblingSheets
{
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleMessageFilter
    {
        [PreserveSig] int HandleInComingCall(int type, IntPtr task, int elapsed, IntPtr info);
        [PreserveSig] int RetryRejectedCall(IntPtr task, int elapsed, int reject);
        [PreserveSig] int MessagePending(IntPtr task, int elapsed, int type);
    }
    // Retries a call for a while when Excel is busy (for example while a cell is being edited).
    public class BusyFilter : IOleMessageFilter
    {
        [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter newValue, out IOleMessageFilter oldValue);
        readonly int maxWait;
        BusyFilter(int ms) { maxWait = ms; }
        public static void Register(int maxWaitMs) { IOleMessageFilter e; CoRegisterMessageFilter(new BusyFilter(maxWaitMs), out e); }
        public static void Unregister() { IOleMessageFilter e; CoRegisterMessageFilter(null, out e); }
        int IOleMessageFilter.HandleInComingCall(int t, IntPtr g, int s, IntPtr b) { return 0; }
        int IOleMessageFilter.RetryRejectedCall(IntPtr g, int elapsed, int reject) { return elapsed < maxWait ? 150 : -1; }
        int IOleMessageFilter.MessagePending(IntPtr g, int s, int t) { return 2; }
    }

    public class ExcelEngine : ICalculator
    {
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        readonly int seconds;
        object app; int pid; volatile bool timedOut;

        public ExcelEngine(int secondsPerFile) { seconds = secondsPerFile; }

        void Open()
        {
            if (app != null) return;
            var t = Type.GetTypeFromProgID("Excel.Application");
            if (t == null) throw new InvalidOperationException("Excel was not found on this computer");
            app = Activator.CreateInstance(t);
            dynamic x = app;
            uint p; GetWindowThreadProcessId(new IntPtr((int)x.Hwnd), out p); pid = (int)p;
            x.Visible = false; x.DisplayAlerts = false; x.ScreenUpdating = false; x.EnableEvents = false;
            x.AskToUpdateLinks = false; x.AutomationSecurity = 3; // macros disabled
        }

        void KillExcel()
        {
            try { if (pid != 0) Process.GetProcessById(pid).Kill(); } catch { }
            pid = 0; app = null;
        }

        public CalcResult Recalculate(string copy, List<CellWrite> writes, List<Place> results)
        {
            Open(); timedOut = false;
            using (new Timer(_ => { timedOut = true; int p = pid; try { if (p != 0) Process.GetProcessById(p).Kill(); } catch { } }, null, seconds * 1000, Timeout.Infinite))
            {
                object book = null;
                try
                {
                    dynamic x = app; object missing = Type.Missing;
                    // UpdateLinks 0, not read-only; a password prompt becomes an error instead of a hang
                    book = x.Workbooks.Open(copy, 0, false, missing, "\u0001", "\u0001", true);
                    dynamic wb = book;
                    if ((bool)wb.ReadOnly) throw new InvalidOperationException("The copy could not be opened for writing");
                    x.CalculateFull();
                    var r = new CalcResult { Old = Read(wb, results) };
                    var before = Snapshot(wb);
                    foreach (var y in writes)
                    {
                        dynamic h = wb.Worksheets[y.Sheet].Cells[y.Row, y.Column];
                        if ((bool)h.HasFormula) throw new InvalidOperationException("The cell contains a formula and was not changed");
                        try { h.Value2 = y.Value; }
                        catch (COMException) { if (timedOut) throw; throw new InvalidOperationException("The cell could not be written. The sheet may be protected (" + y.Sheet + ")"); }
                    }
                    x.CalculateFull();
                    r.New = Read(wb, results);
                    CountChanges(before, Snapshot(wb), r);
                    wb.Save();
                    wb.Close(false);
                    return r;
                }
                catch (Exception e)
                {
                    if (timedOut) { KillExcel(); throw new TimeoutException("The file did not finish within " + seconds + " seconds and was stopped"); }
                    if (book != null) { try { ((dynamic)book).Close(false); } catch { KillExcel(); } }
                    else { try { int w = ((dynamic)app).Hwnd; if (w == 0) KillExcel(); } catch { KillExcel(); } }
                    if (e is COMException) throw new InvalidOperationException("Excel error: " + e.Message);
                    throw;
                }
            }
        }

        static object ToValue(object v)
        {
            if (v == null) return null;
            if (v is int) return ErrorName((int)v);         // an int in Value2 is always a cell error
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            if (v is string) return v;
            return Convert.ToDouble(v, CultureInfo.InvariantCulture);
        }
        static string ErrorName(int k)
        {
            switch (k & 0xFFFF)
            {
                case 2000: return "#NULL!"; case 2007: return "#DIV/0!"; case 2015: return "#VALUE!"; case 2023: return "#REF!";
                case 2029: return "#NAME?"; case 2036: return "#NUM!"; case 2042: return "#N/A"; default: return "#ERROR";
            }
        }
        static object[] Read(dynamic wb, List<Place> l)
        {
            var o = new object[l.Count];
            for (int i = 0; i < l.Count; i++) { object v = wb.Worksheets[l[i].Sheet].Cells[l[i].Row, l[i].Column].Value2; o[i] = ToValue(v); }
            return o;
        }

        class SheetImage { public string Name; public int R, C; public object[,] V; }
        static List<SheetImage> Snapshot(dynamic wb)
        {
            var l = new List<SheetImage>(); int n = wb.Worksheets.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic ws = wb.Worksheets[i]; dynamic u = ws.UsedRange;
                if ((double)u.CountLarge > 2000000) continue;
                object v = u.Value2;
                var d = v as object[,];
                if (d == null) { d = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 }); d[1, 1] = v; }
                l.Add(new SheetImage { Name = ws.Name, R = u.Row, C = u.Column, V = d });
            }
            return l;
        }
        static void CountChanges(List<SheetImage> a, List<SheetImage> b, CalcResult r)
        {
            for (int i = 0; i < a.Count && i < b.Count; i++)
            {
                var x = a[i].V; var y = b[i].V;
                if (x.GetLength(0) != y.GetLength(0) || x.GetLength(1) != y.GetLength(1)) continue;
                for (int s = 1; s <= x.GetLength(0); s++)
                    for (int c = 1; c <= x.GetLength(1); c++)
                    {
                        if (Equals(x[s, c], y[s, c])) continue;
                        r.ChangedCells++;
                        if (y[s, c] is int && !(x[s, c] is int)) { r.NewErrors++; if (r.FirstNewError == "") r.FirstNewError = a[i].Name + "!" + Util.Address(a[i].R + s - 1, a[i].C + c - 1); }
                    }
            }
        }

        public void Dispose()
        {
            if (app == null) return;
            int p = pid;
            try { ((dynamic)app).Quit(); } catch { }
            try { Marshal.FinalReleaseComObject(app); } catch { }
            app = null; GC.Collect(); GC.WaitForPendingFinalizers();
            try { var s = Process.GetProcessById(p); if (!s.WaitForExit(5000)) s.Kill(); } catch { }
            pid = 0;
        }
    }
}

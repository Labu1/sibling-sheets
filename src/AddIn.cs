// The add-in Excel loads: adds a ribbon button and opens the window.
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Sibling Sheets"), AssemblyVersion("0.1.1.0"), ComVisible(false)]

namespace SiblingSheets
{
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object Application, [In] int ConnectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int RemoveMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }
    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility { [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string RibbonID); }

    public class ExcelLink : IExcelLink
    {
        readonly object app; string tempFile;
        public ExcelLink(object u) { app = u; }
        public Selection GetSelection()
        {
            try
            {
                dynamic x = app; dynamic wb = x.ActiveWorkbook;
                if (wb == null) throw new InvalidOperationException("No workbook is open in Excel.");
                dynamic h = x.ActiveCell;
                if (h == null) throw new InvalidOperationException("Select a cell.");
                string full = wb.FullName, name = wb.Name, ext = Path.GetExtension(name).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xlsm") throw new InvalidOperationException("The example must be a saved .xlsx workbook.");
                CleanUp(); tempFile = Path.Combine(Path.GetTempPath(), "SiblingSheets_" + Guid.NewGuid().ToString("N") + ext);
                wb.SaveCopyAs(tempFile); // include unsaved edits; the open workbook is not touched
                return new Selection { BookPath = full.StartsWith("http", StringComparison.OrdinalIgnoreCase) ? null : full, BookName = name, ReadPath = tempFile, Sheet = h.Worksheet.Name, Row = h.Row, Column = h.Column };
            }
            catch (COMException) { throw new InvalidOperationException("Excel is not responding right now. If you are editing a cell, press Enter or Esc and try again."); }
        }
        public ICalculator Calculator() { return new FilteredExcel(); }
        // Opens in the running Excel; the .xlsx file type may belong to another program
        public void OpenWorkbook(string path)
        {
            try { dynamic x = app; x.Workbooks.Open(path); }
            catch (COMException) { throw new InvalidOperationException("Excel could not open the file. If you are editing a cell, press Enter or Esc and try again."); }
        }
        public void CleanUp() { try { if (tempFile != null) File.Delete(tempFile); } catch { } }

        class FilteredExcel : ICalculator
        {
            readonly ExcelEngine m = new ExcelEngine(120);
            public FilteredExcel() { BusyFilter.Register(60000); }
            public CalcResult Recalculate(string k, System.Collections.Generic.List<CellWrite> y, System.Collections.Generic.List<Place> s) { return m.Recalculate(k, y, s); }
            public void Dispose() { m.Dispose(); BusyFilter.Unregister(); }
        }
    }

    [ComVisible(true), Guid("7C1B0E52-6D0B-4B57-9A0E-2F4C7C1D5E21"), ProgId("SiblingSheets.AddIn"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class AddIn : IDTExtensibility2, IRibbonExtensibility
    {
        object app; MainForm form; readonly object gate = new object(); bool opening;

        public string GetCustomUI(string id)
        {
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"><ribbon><tabs><tab id=\"kdSekme\" label=\"Sibling Sheets\"><group id=\"kdGrup\" label=\"Bulk change\">" +
                "<button id=\"kdAc\" label=\"Change this number in all files\" size=\"large\" imageMso=\"ReplaceDialog\" onAction=\"Open\" screentip=\"Finds the selected number in similar workbooks and changes it in copies\"/>" +
                "</group></tab></tabs></ribbon></customUI>";
        }

        public void Open(object button)
        {
            lock (gate)
            {
                if (form != null) { try { form.BeginInvoke((Action)(() => { form.WindowState = FormWindowState.Normal; form.Activate(); })); return; } catch { form = null; } }
                if (opening) return;
                opening = true;
            }
            var t = new Thread(() =>
            {
                ExcelLink b = null;
                try
                {
                    BusyFilter.Register(8000);
                    Application.EnableVisualStyles();
                    b = new ExcelLink(app);
                    var e = new MainForm(b);
                    e.Shown += (s, a) => { lock (gate) { form = e; opening = false; } e.Activate(); e.PickCell(); };
                    Application.Run(e);
                }
                catch (Exception e) { MessageBox.Show("Sibling Sheets could not be opened:\n" + e, "Sibling Sheets"); }
                finally { lock (gate) { form = null; opening = false; } if (b != null) b.CleanUp(); try { BusyFilter.Unregister(); } catch { } GC.Collect(); }
            }) { IsBackground = true };
            t.SetApartmentState(ApartmentState.STA); t.Start();
        }
        void CloseForm() { var e = form; if (e != null) try { e.BeginInvoke((Action)(() => Application.ExitThread())); } catch { } }

        public void OnConnection(object Application, int ConnectMode, object AddInInst, ref Array custom) { app = Application; }
        public void OnDisconnection(int RemoveMode, ref Array custom) { CloseForm(); app = null; GC.Collect(); GC.WaitForPendingFinalizers(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { CloseForm(); }
    }
}

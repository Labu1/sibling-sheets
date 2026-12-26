// Three-step window: what changes, review, results.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace SiblingSheets
{
    public class Selection { public string BookPath, ReadPath, BookName, Sheet; public int Row, Column; }
    public interface IExcelLink { Selection GetSelection(); ICalculator Calculator(); void OpenWorkbook(string path); }

    public class MainForm : Form
    {
        static readonly Color Accent = Color.FromArgb(31, 78, 69), RedFill = Color.FromArgb(255, 199, 206), YellowFill = Color.FromArgb(255, 242, 204), GreenFill = Color.FromArgb(222, 240, 226), GrayFill = Color.FromArgb(240, 240, 240);
        readonly IExcelLink excel;
        readonly Job job = new Job();
        Book exampleBook; string exampleBookPath, exampleBookName; Report report;
        volatile bool stop; bool working, loading;

        readonly Panel p1 = new Panel(), p2 = new Panel(), p3 = new Panel();
        readonly Label steps = new Label(), identityLabel = new Label(), interpretation = new Label(), statusText = new Label(), summary = new Label(), candidateTitle = new Label(), reportSummary = new Label(), exampleTitle = new Label(), targetTitle = new Label();
        readonly TextBox newValueBox = new TextBox(), folderBox = new TextBox(), manualAddress = new TextBox();
        readonly CheckBox subfolders = new CheckBox();
        readonly DataGridView resultGrid = MakeGrid(), fileGrid = MakeGrid(), candidateGrid = MakeGrid(), exampleGrid = MakeGrid(), targetGrid = MakeGrid(), reportGrid = MakeGrid();
        readonly ComboBox filterBox = new ComboBox();
        readonly ProgressBar progressBar = new ProgressBar();
        readonly Button stopButton, scanButton, applyButton, approveAllButton, approveButton, skipButton, addButton;
        SplitContainer split;

        public MainForm(IExcelLink e)
        {
            excel = e;
            Text = "Sibling Sheets"; Font = new Font("Segoe UI", 9.5f); BackColor = Color.White;
            AutoScaleMode = AutoScaleMode.Dpi; ClientSize = new Size(1120, 720); MinimumSize = new Size(900, 600); StartPosition = FormStartPosition.CenterScreen;

            steps.Dock = DockStyle.Top; steps.Height = 44; steps.BackColor = Accent; steps.ForeColor = Color.White; steps.TextAlign = ContentAlignment.MiddleLeft; steps.Padding = new Padding(14, 0, 0, 0); steps.Font = new Font(Font.FontFamily, 11.5f, FontStyle.Bold);
            var footer = new Panel { Dock = DockStyle.Bottom, Height = 34, BackColor = GrayFill, Padding = new Padding(10, 5, 10, 5) };
            stopButton = MakeButton("Stop", (s, a) => { stop = true; statusText.Text = "Stopping after the current file..."; }); stopButton.Dock = DockStyle.Right; stopButton.Visible = false; stopButton.AutoSize = false; stopButton.Width = 90;
            progressBar.Dock = DockStyle.Right; progressBar.Width = 260; progressBar.Visible = false;
            statusText.Dock = DockStyle.Fill; statusText.TextAlign = ContentAlignment.MiddleLeft; statusText.AutoEllipsis = true;
            footer.Controls.Add(statusText); footer.Controls.Add(progressBar); footer.Controls.Add(stopButton);
            foreach (var p in new[] { p1, p2, p3 }) { p.Dock = DockStyle.Fill; p.Padding = new Padding(16, 12, 16, 10); Controls.Add(p); }
            Controls.Add(footer); Controls.Add(steps);

            scanButton = MakeButton("Scan files", (s, a) => Scan(), true);
            applyButton = MakeButton("Create copies", (s, a) => Apply(), true);
            approveAllButton = MakeButton("Approve all strong matches", (s, a) => ApproveAllStrong());
            approveButton = MakeButton("Approve and go to next", (s, a) => Approve(), true);
            skipButton = MakeButton("Skip this file", (s, a) => SkipFile());
            addButton = MakeButton("Add cell", (s, a) => AddByAddress());
            BuildStep1(); BuildStep2(); BuildStep3(); ShowStep(1);
            FormClosing += (s, a) =>
            {
                if (working && a.CloseReason == CloseReason.UserClosing) { stop = true; a.Cancel = true; statusText.Text = "Stopping the current work first. You can close the window after that."; }
            };
        }

        // ---- small helpers
        static DataGridView MakeGrid()
        {
            var g = new DataGridView
            {
                AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false, RowHeadersVisible = false, BackgroundColor = Color.White, BorderStyle = BorderStyle.FixedSingle, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false,
                Dock = DockStyle.Fill, GridColor = Color.FromArgb(225, 225, 225), CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal, EnableHeadersVisualStyles = false, ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing, ColumnHeadersHeight = 28, EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2
            };
            g.RowTemplate.Height = 25; g.ColumnHeadersDefaultCellStyle.BackColor = GrayFill; g.ColumnHeadersDefaultCellStyle.SelectionBackColor = GrayFill;
            g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(205, 226, 240); g.DefaultCellStyle.SelectionForeColor = Color.Black;
            g.DataError += (s, a) => { a.ThrowException = false; };
            return g;
        }
        static DataGridViewColumn Column(DataGridView g, string name, string title, int best, bool editable = false, bool fill = false)
        {
            var c = new DataGridViewTextBoxColumn { Name = name, HeaderText = title, Width = best, ReadOnly = !editable, SortMode = DataGridViewColumnSortMode.NotSortable };
            if (fill) { c.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill; c.MinimumWidth = best; }
            if (editable) c.DefaultCellStyle.BackColor = Color.FromArgb(255, 252, 235);
            g.Columns.Add(c); return c;
        }
        static Button MakeButton(string t, EventHandler e, bool primary = false)
        {
            var b = new Button { Text = t, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(10, 3, 10, 3), Margin = new Padding(0, 0, 8, 0), FlatStyle = FlatStyle.Flat, BackColor = primary ? Accent : Color.White, ForeColor = primary ? Color.White : Color.Black, UseVisualStyleBackColor = false };
            b.FlatAppearance.BorderColor = primary ? Accent : Color.Silver; b.Click += e;
            if (primary) b.EnabledChanged += (s, a) => { b.BackColor = b.FlatAppearance.BorderColor = b.Enabled ? Accent : Color.Gainsboro; };
            return b;
        }
        static Label Heading(string t) { return new Label { Text = t, AutoSize = true, Font = new Font("Segoe UI", 10.5f, FontStyle.Bold), ForeColor = Accent, Margin = new Padding(0, 10, 0, 4) }; }
        static FlowLayoutPanel Line(params Control[] c)
        {
            var f = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0, 2, 0, 2) };
            foreach (var x in c) { if (!(x is Button)) x.Margin = new Padding(0, 5, 8, 0); f.Controls.Add(x); }
            return f;
        }
        static TableLayoutPanel Stack(Control parent)
        {
            var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1 }; t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); parent.Controls.Add(t); return t;
        }
        static void Put(TableLayoutPanel t, Control c, bool grow = false, int percent = 100)
        {
            t.RowStyles.Add(grow ? new RowStyle(SizeType.Percent, percent) : new RowStyle(SizeType.AutoSize)); t.RowCount = t.RowStyles.Count; t.Controls.Add(c, 0, t.RowCount - 1);
        }
        void ShowStep(int n)
        {
            p1.Visible = n == 1; p2.Visible = n == 2; p3.Visible = n == 3;
            steps.Text = string.Join("     ", new[] { "1  What changes", "2  Review", "3  Results" }.Select((a, i) => i + 1 == n ? "→  " + a : a).ToArray());
            if (n == 1) statusText.Text = "Original files are never modified. Changes are written only to copies.";
        }
        void Notify(string m) { MessageBox.Show(this, m, Text, MessageBoxButtons.OK, MessageBoxIcon.Information); }

        // Runs long work on its own thread.
        void RunWork(Action work, Action done)
        {
            stop = false; working = true; stopButton.Visible = progressBar.Visible = true; progressBar.Value = 0; p1.Enabled = p2.Enabled = p3.Enabled = false;
            var t = new Thread(() =>
            {
                Exception h = null; try { work(); } catch (Exception e) { h = e; }
                BeginInvoke((Action)(() =>
                {
                    working = false; stopButton.Visible = progressBar.Visible = false; p1.Enabled = p2.Enabled = p3.Enabled = true;
                    if (h != null) { statusText.Text = "The work could not be completed."; Notify("The work could not be completed:\n" + h.Message); } else done();
                }));
            }) { IsBackground = true };
            t.SetApartmentState(ApartmentState.STA); t.Start();
        }
        void Progress(string prefix, int i, int n, string name)
        {
            BeginInvoke((Action)(() => { progressBar.Maximum = Math.Max(1, n); progressBar.Value = Math.Min(i, progressBar.Maximum); if (!stop) statusText.Text = prefix + " " + i + " / " + n + "   " + name; }));
        }

        // ---- step 1
        void BuildStep1()
        {
            var t = Stack(p1);
            Put(t, Heading("Cell to change"));
            Put(t, Line(MakeButton("Use the cell selected in Excel", (s, a) => PickCell()), new Label { Text = "Click the cell that holds the number in Excel, then press this button.", AutoSize = true, ForeColor = Color.DimGray }));
            identityLabel.AutoSize = true; identityLabel.MaximumSize = new Size(1060, 0); identityLabel.Padding = new Padding(10, 8, 10, 8); identityLabel.BackColor = GrayFill; identityLabel.Text = "No cell selected yet."; identityLabel.Margin = new Padding(0, 6, 0, 0);
            Put(t, identityLabel);
            newValueBox.Width = 120; interpretation.AutoSize = true; interpretation.ForeColor = Accent; newValueBox.TextChanged += (s, a) => InterpretNewValue();
            Put(t, Line(new Label { Text = "New value:", AutoSize = true }, newValueBox, interpretation));
            Put(t, Heading("Results to watch"));
            Put(t, Line(MakeButton("Add the cell selected in Excel as a result", (s, a) => AddResult()), MakeButton("Remove selected row", (s, a) => { if (resultGrid.CurrentRow != null) resultGrid.Rows.Remove(resultGrid.CurrentRow); }), new Label { Text = "Set a limit to highlight files that exceed it in red.", AutoSize = true, ForeColor = Color.DimGray }));
            Column(resultGrid, "name", "Result", 260, true, true); Column(resultGrid, "cell", "Cell", 180); Column(resultGrid, "current", "Current result", 130); Column(resultGrid, "min", "Min", 110, true); Column(resultGrid, "max", "Max", 110, true);
            Put(t, resultGrid, true);
            Put(t, Heading("Folder to scan"));
            folderBox.Width = 640; subfolders.Text = "Include subfolders"; subfolders.Checked = true; subfolders.AutoSize = true;
            Put(t, Line(folderBox, MakeButton("Browse...", (s, a) => { using (var d = new FolderBrowserDialog { SelectedPath = folderBox.Text, ShowNewFolderButton = false }) if (d.ShowDialog(this) == DialogResult.OK) folderBox.Text = d.SelectedPath; }), subfolders));
            Put(t, new Panel { Height = 6 }); Put(t, Line(scanButton));
        }

        Cell CellFromSelection(bool newBook)
        {
            var s = excel.GetSelection();
            if (newBook)
            {
                exampleBook = Book.Read(s.ReadPath); exampleBookPath = s.BookPath; exampleBookName = s.BookName; job.ExamplePath = s.ReadPath;
            }
            else if (s.BookName != exampleBookName) throw new InvalidOperationException("The result cell must be in the example workbook (" + exampleBookName + "). Currently active: " + s.BookName);
            var sf = exampleBook.FindSheet(s.Sheet); return sf == null ? null : sf.GetMerged(s.Row, s.Column);
        }

        public void PickCell()
        {
            try
            {
                job.Example = null; resultGrid.Rows.Clear(); identityLabel.Text = "No cell selected yet."; interpretation.Text = "";
                var h = CellFromSelection(true);
                if (h == null || (h.Formula == null && !h.Number.HasValue)) { Notify("The selected cell has no number. Select the cell that holds the number."); return; }
                if (h.Formula != null)
                {
                    bool b; var l = Formula.Refs(h, out b).Where(x => x.Single).Select(x => { var s = exampleBook.FindSheet(x.Sheet); return s == null ? null : s.Get(x.R1, x.C1); }).Where(x => x != null && x.IsConstant).Distinct().Take(8).Select(x => "   " + x.FullAddress + " = " + Util.Fmt(x.Number.Value) + "   " + Identity.Of(x, false).Label).ToArray();
                    Notify(h.FullAddress + " contains a formula, so a number will not be written over it." + (l.Length > 0 ? "\n\nConstants that feed this formula:\n" + string.Join("\n", l) + "\n\nSelect one of these and try again." : "")); return;
                }
                var k = Identity.Of(h, true); job.Example = k;
                var users = exampleBook.Map.DependentsOf(h);
                identityLabel.Text = exampleBookName + "   " + h.FullAddress + "  =  " + Util.FormatValue(h.Number.Value, k.UnitKey == "%format") + (k.UnitText != "" && k.UnitKey != "%format" ? " " + k.UnitText : "") +
                    "\nLabel:  " + (k.Left != "" ? k.Left : "none") + (k.Section != "" ? "        Section:  " + k.Section : "") + (k.Above != "" ? "        Text above:  " + k.Above : "") +
                    "\nUsed by formulas:  " + (users.Count == 0 ? "none. No result will change with this number, so make sure this is the right cell." : users.Count + " (" + string.Join(", ", users.Take(4).Select(x => x.FullAddress + " " + Identity.Of(x, false).Label).ToArray()) + (users.Count > 4 ? "..." : "") + ")") +
                    (k.Label == "" ? "\nWARNING: there is no label next to this cell, so it cannot be recognized reliably in other files." : "");
                foreach (var s in exampleBook.Map.FinalResults(h, 6)) AddResultRow(s);
                if (folderBox.Text == "" && !string.IsNullOrEmpty(exampleBookPath)) folderBox.Text = Path.GetDirectoryName(exampleBookPath);
                InterpretNewValue(); newValueBox.Focus();
            }
            catch (Exception e) { Notify(e.Message); }
        }
        void AddResult()
        {
            if (job.Example == null) { Notify("Pick the cell to change first."); return; }
            try
            {
                var h = CellFromSelection(false);
                if (h == null) { Notify("The selected cell is empty."); return; }
                if (h.Formula == null) { Notify("This cell has no formula, so its result will not change."); return; }
                AddResultRow(h);
            }
            catch (Exception e) { Notify(e.Message); }
        }
        void AddResultRow(Cell h)
        {
            if (resultGrid.Rows.Cast<DataGridViewRow>().Any(r => (string)r.Cells["cell"].Value == h.FullAddress)) return;
            var k = Identity.Of(h, false);
            int i = resultGrid.Rows.Add(k.Label != "" ? k.Label : h.FullAddress, h.FullAddress, h.Number.HasValue ? Util.Fmt(Math.Round(h.Number.Value, 6)) + (k.UnitKey != "%format" ? " " + k.UnitText : "") : h.Text ?? "", "", "");
            resultGrid.Rows[i].Tag = k;
        }
        bool InterpretNewValue()
        {
            if (job.Example == null || newValueBox.Text.Trim() == "") { interpretation.Text = ""; return false; }
            try
            {
                bool y = job.Example.UnitKey == "%format"; job.NewValue = Util.ParseNumber(newValueBox.Text, y);
                interpretation.ForeColor = Accent; interpretation.Text = Util.FormatValue(job.Example.Cell.Number.Value, y) + "  →  " + Util.FormatValue(job.NewValue, y) + (y ? "" : " " + job.Example.UnitText); return true;
            }
            catch (FormatException e) { interpretation.ForeColor = Color.Firebrick; interpretation.Text = e.Message; return false; }
        }

        public void Scan()
        {
            if (job.Example == null) { Notify("Pick the cell to change first."); return; }
            if (!InterpretNewValue()) { Notify(interpretation.Text != "" ? interpretation.Text : "Enter the new value."); return; }
            if (Util.Near(job.NewValue, job.Example.Cell.Number.Value)) { Notify("The new value is the same as the old one."); return; }
            if (!Directory.Exists(folderBox.Text)) { Notify("Choose the folder to scan."); return; }
            resultGrid.EndEdit(); job.Results.Clear();
            foreach (DataGridViewRow r in resultGrid.Rows)
            {
                var s = new ResultSpec { Identity = (Identity)r.Tag, Name = Convert.ToString(r.Cells["name"].Value) }; bool y = s.Identity.UnitKey == "%format";
                try
                {
                    var a = Convert.ToString(r.Cells["min"].Value); var c = Convert.ToString(r.Cells["max"].Value);
                    if (a.Trim() != "") s.Min = Util.ParseNumber(a, y); if (c.Trim() != "") s.Max = Util.ParseNumber(c, y);
                }
                catch (FormatException e) { Notify(s.Name + " limit: " + e.Message); return; }
                job.Results.Add(s);
            }
            job.Folder = folderBox.Text; job.Subfolders = subfolders.Checked; job.ExampleOriginalPath = exampleBookPath;
            RunWork(() => Processor.Scan(job, (i, n, name) => Progress("Scanning", i, n, name), () => stop), () =>
            {
                if (stop) { statusText.Text = "Scan stopped."; return; }
                if (job.Files.Count == 0) { Notify("There are no Excel files in this folder."); return; }
                ShowExample(); ShowStep(2); filterBox.SelectedIndex = job.Files.Any(d => d.Status == Status.Unsure) ? 1 : 0; ListFiles(); statusText.Text = "Approve the strong matches first, then review the rest one by one.";
            });
        }

        // ---- step 2
        void BuildStep2()
        {
            var t = Stack(p2);
            summary.AutoSize = true; summary.Margin = new Padding(0, 0, 0, 6); summary.Font = new Font(Font.FontFamily, 10.5f);
            Put(t, summary);
            filterBox.DropDownStyle = ComboBoxStyle.DropDownList; filterBox.Width = 210; filterBox.Items.AddRange(new object[] { "All", "Needs review", "Strong matches", "Not found", "Already has new value", "Cannot be processed", "Approved" }); filterBox.SelectedIndex = 0; filterBox.SelectedIndexChanged += (s, a) => ListFiles();
            Put(t, Line(new Label { Text = "Show:", AutoSize = true }, filterBox, approveAllButton));
            split = new SplitContainer { Dock = DockStyle.Fill, Size = new Size(1080, 480), SplitterDistance = 430, SplitterWidth = 8 };
            Column(fileGrid, "file", "File", 150, false, true); Column(fileGrid, "status", "Status", 95); Column(fileGrid, "score", "Score", 48); Column(fileGrid, "decision", "Decision", 80);
            // Windows raises SelectionChanged before CurrentRow moves, so the selected row is used and both events are watched.
            EventHandler fileMoved = (s, a) => { if (!loading && Picked<FileMatch>(fileGrid) != shown) ShowCandidates(); };
            fileGrid.SelectionChanged += fileMoved; fileGrid.CurrentCellChanged += fileMoved; split.Panel1.Controls.Add(fileGrid);
            var right = Stack(split.Panel2);
            candidateTitle.AutoSize = true; candidateTitle.MaximumSize = new Size(620, 0); candidateTitle.Margin = new Padding(0, 0, 0, 6); Put(right, candidateTitle);
            candidateGrid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "tick", HeaderText = "Write", Width = 42 });
            Column(candidateGrid, "cell", "Cell", 105); Column(candidateGrid, "label", "Label", 130, false, true); Column(candidateGrid, "old", "Current", 80); Column(candidateGrid, "new", "New value", 85, true); Column(candidateGrid, "score", "Score", 48);
            candidateGrid.CurrentCellDirtyStateChanged += (s, a) => { if (candidateGrid.CurrentCell is DataGridViewCheckBoxCell && candidateGrid.IsCurrentCellDirty) candidateGrid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            EventHandler candidateMoved = (s, a) => { if (!loading && Picked<Candidate>(candidateGrid) != previewed) ShowPreview(); };
            candidateGrid.SelectionChanged += candidateMoved; candidateGrid.CurrentCellChanged += candidateMoved;
            Put(right, candidateGrid, true, 38);
            var pair = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = new Padding(0, 6, 0, 0) }; pair.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); pair.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); pair.RowStyles.Add(new RowStyle(SizeType.AutoSize)); pair.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            exampleTitle.AutoSize = targetTitle.AutoSize = true; pair.Controls.Add(exampleTitle, 0, 0); pair.Controls.Add(targetTitle, 1, 0); pair.Controls.Add(exampleGrid, 0, 1); pair.Controls.Add(targetGrid, 1, 1);
            Put(right, pair, true, 62);
            Put(right, Line(approveButton, skipButton)); manualAddress.Width = 130; Put(right, Line(new Label { Text = "Right cell not listed? Enter its address (Sheet!C5):", AutoSize = true }, manualAddress, addButton));
            Put(t, split, true);
            Put(t, Line(MakeButton("Back", (s, a) => ShowStep(1)), applyButton));
        }

        IEnumerable<FileMatch> Filtered()
        {
            switch (filterBox.SelectedIndex)
            {
                case 1: return job.Files.Where(d => d.Status == Status.Unsure);
                case 2: return job.Files.Where(d => d.Status == Status.Strong);
                case 3: return job.Files.Where(d => d.Status == Status.NotFound);
                case 4: return job.Files.Where(d => d.Status == Status.AlreadyNew);
                case 5: return job.Files.Where(d => d.Status == Status.Skipped);
                case 6: return job.Files.Where(d => d.Approved);
                default: return job.Files.OrderBy(d => d.Status == Status.Unsure ? 0 : d.Status == Status.Strong ? 1 : 2);
            }
        }
        static string StatusName(Status d) { return d == Status.Strong ? "Strong" : d == Status.Unsure ? "Unsure" : d == Status.NotFound ? "Not found" : d == Status.AlreadyNew ? "Already new" : "Unusable"; }
        static string DecisionName(FileMatch d) { return d.Approved ? "Approved" : d.Decided ? "Skipped" : d.Status == Status.Strong || d.Status == Status.Unsure ? "Pending" : ""; }
        void PaintRow(DataGridViewRow r)
        {
            var d = (FileMatch)r.Tag; r.Cells["decision"].Value = DecisionName(d);
            r.DefaultCellStyle.BackColor = d.Approved ? GreenFill : d.Status == Status.Unsure && !d.Decided ? YellowFill : d.Status == Status.Skipped ? GrayFill : Color.White;
        }
        void ListFiles()
        {
            loading = true; fileGrid.Rows.Clear();
            foreach (var d in Filtered())
            {
                int i = fileGrid.Rows.Add(d.RelativePath, StatusName(d.Status), d.Candidates.Count > 0 ? d.Candidates[0].Score.ToString("0") : "", ""); fileGrid.Rows[i].Tag = d; fileGrid.Rows[i].Cells["file"].ToolTipText = d.RelativePath; PaintRow(fileGrid.Rows[i]);
            }
            loading = false; Summarize(); ShowCandidates();
        }
        void Summarize()
        {
            Func<Status, int> n = d => job.Files.Count(x => x.Status == d); int prefix = job.Files.Count(d => d.Approved), strongLeft = job.Files.Count(d => d.Status == Status.Strong && !d.Approved && !d.Decided);
            summary.Text = job.Files.Count + " files:   " + n(Status.Strong) + " strong,   " + n(Status.Unsure) + " unsure,   " + n(Status.NotFound) + " not found,   " + n(Status.AlreadyNew) + " already new,   " + n(Status.Skipped) + " cannot be processed";
            approveAllButton.Text = "Approve all strong matches (" + strongLeft + ")"; approveAllButton.Enabled = strongLeft > 0; applyButton.Text = "Create copies (" + prefix + " files)"; applyButton.Enabled = prefix > 0;
        }
        static T Picked<T>(DataGridView g) where T : class
        {
            var row = g.SelectedRows.Count > 0 ? g.SelectedRows[0] : g.CurrentRow; return row == null ? null : (T)row.Tag;
        }
        // What the right side shows. Buttons act on these, never on a selection that is not visible yet.
        FileMatch shown; Candidate previewed;

        void ShowCandidates()
        {
            loading = true; candidateGrid.Rows.Clear(); targetGrid.Columns.Clear(); targetTitle.Text = ""; var d = shown = Picked<FileMatch>(fileGrid);
            candidateTitle.Text = d == null ? "No files in this list." : d.RelativePath + "\n" + d.Note;
            approveButton.Enabled = skipButton.Enabled = addButton.Enabled = manualAddress.Enabled = d != null && d.Status != Status.Skipped;
            if (d != null)
                foreach (var a in d.Candidates)
                {
                    bool y = a.Identity.UnitKey == "%format";
                    int i = candidateGrid.Rows.Add(a.Selected, a.Cell.FullAddress, a.Identity.Label + (a.Identity.Section != "" ? "  (" + a.Identity.Section + ")" : ""), Util.FormatValue(a.Cell.Number.Value, y) + (y ? "" : " " + a.Identity.UnitText), a.NewValue.HasValue ? Util.FormatValue(a.NewValue.Value, y) : "", a.Score.ToString("0"));
                    candidateGrid.Rows[i].Tag = a; foreach (DataGridViewCell c in candidateGrid.Rows[i].Cells) c.ToolTipText = a.Reason;
                }
            loading = false; ShowPreview();
        }

        string previewPath; Book previewBook;
        void ShowPreview()
        {
            var d = shown; var a = previewed = d == null ? null : Picked<Candidate>(candidateGrid); if (a == null) { targetGrid.Columns.Clear(); targetTitle.Text = ""; return; }
            try
            {
                if (previewPath != d.FilePath) { previewBook = Book.Read(d.FilePath); previewPath = d.FilePath; }
                FillPreview(targetGrid, previewBook.FindSheet(a.Cell.Sheet.Name), a.Cell.Row, a.Cell.Column); targetTitle.Text = "This file:  " + a.Cell.FullAddress;
            }
            catch (Exception e) { targetTitle.Text = e.Message; }
        }
        void ShowExample() { var h = job.Example.Cell; FillPreview(exampleGrid, h.Sheet, h.Row, h.Column); exampleTitle.Text = "Example:  " + exampleBookName + "  " + h.FullAddress; }
        static void FillPreview(DataGridView g, Sheet s, int r0, int c0)
        {
            g.Columns.Clear(); g.ReadOnly = true; g.DefaultCellStyle.SelectionBackColor = Color.White; g.CellBorderStyle = DataGridViewCellBorderStyle.Single; g.RowTemplate.Height = 22;
            int c1 = Math.Max(1, c0 - 3), r1 = Math.Max(1, r0 - 5);
            var no = new DataGridViewTextBoxColumn { HeaderText = "", Width = 34, SortMode = DataGridViewColumnSortMode.NotSortable }; no.DefaultCellStyle.BackColor = no.DefaultCellStyle.SelectionBackColor = GrayFill; g.Columns.Add(no);
            for (int c = c1; c < c1 + 5; c++) g.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = Util.ColumnName(c), Width = c == c1 ? 110 : 62, SortMode = DataGridViewColumnSortMode.NotSortable });
            for (int r = r1; r < r1 + 12; r++)
            {
                var v = new object[6]; v[0] = r;
                for (int c = c1; c < c1 + 5; c++) { var h = s.Get(r, c); v[c - c1 + 1] = h == null ? "" : h.Number.HasValue ? Util.FormatValue(Math.Round(h.Number.Value, 6), s.Book.FormatUnit(h) == "%") : h.Formula != null && h.Text == null ? "=" + h.Formula : h.Text; }
                int i = g.Rows.Add(v);
                if (r == r0) { var st = g.Rows[i].Cells[c0 - c1 + 1].Style; st.BackColor = st.SelectionBackColor = Color.Gold; st.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold); }
            }
            g.ClearSelection();
        }

        // Stores the ticks of the grid in the file. Reports a bad value and returns false.
        bool ReadTicks(bool useHighlighted)
        {
            candidateGrid.EndEdit(); var ticked = new List<Candidate>();
            foreach (DataGridViewRow r in candidateGrid.Rows) if (Equals(r.Cells["tick"].Value, true)) ticked.Add((Candidate)r.Tag);
            var name = shown.Candidates;
            if (ticked.Count == 0 && name.Count > 1 && name[1].Score >= Matcher.AskLimit && name[0].Score - name[1].Score < Matcher.CloseGap && name[0].Score < 100)
            { Notify("This file has more than one close candidate. Tick the cells to change in the \"Write\" column. You can tick more than one."); return false; }
            if (ticked.Count == 0 && useHighlighted && previewed != null) ticked.Add(previewed);
            if (ticked.Count == 0) { Notify("There is no cell to approve. Add the right cell by address or skip the file."); return false; }
            foreach (DataGridViewRow r in candidateGrid.Rows)
            {
                var a = (Candidate)r.Tag; if (!ticked.Contains(a)) continue;
                try { a.NewValue = Util.ParseNumber(Convert.ToString(r.Cells["new"].Value), a.Identity.UnitKey == "%format"); }
                catch (FormatException e) { Notify(a.Cell.FullAddress + ": " + e.Message); return false; }
            }
            foreach (var a in shown.Candidates) a.Selected = ticked.Contains(a);
            return true;
        }
        void Approve() { if (shown == null || !ReadTicks(true)) return; shown.Decided = true; NextFile(); }
        void SkipFile() { if (shown == null) return; foreach (var a in shown.Candidates) a.Selected = false; shown.Decided = true; NextFile(); }
        void NextFile()
        {
            var current = fileGrid.Rows.Cast<DataGridViewRow>().First(x => x.Tag == shown); PaintRow(current); Summarize(); int i = current.Index;
            for (int k = 1; k < fileGrid.Rows.Count; k++)
            {
                var r = fileGrid.Rows[(i + k) % fileGrid.Rows.Count]; var d = (FileMatch)r.Tag;
                if (!d.Decided && !d.Approved && (d.Status == Status.Unsure || d.Status == Status.Strong)) { fileGrid.CurrentCell = r.Cells[0]; if (shown != d) ShowCandidates(); return; }
            }
            ShowCandidates(); statusText.Text = "No files in this list are waiting for a decision.";
        }
        public void ApproveAllStrong()
        {
            foreach (var d in job.Files.Where(x => x.Status == Status.Strong && !x.Decided && !x.Approved)) { d.Candidates[0].Selected = true; d.Decided = true; }
            foreach (DataGridViewRow r in fileGrid.Rows) PaintRow(r);
            Summarize(); ShowCandidates();
        }
        void AddByAddress()
        {
            var d = shown; if (d == null) return;
            try
            {
                var k = Book.Read(d.FilePath); var y = manualAddress.Text.Trim(); int u = y.LastIndexOf('!');
                var s = u > 0 ? k.FindSheet(y.Substring(0, u).Trim('\'')) : k.Sheets.Count == 1 ? k.Sheets[0] : null;
                if (s == null) { Notify("Sheet not found. Example: " + k.Sheets[0].Name + "!C5"); return; }
                var parsed = Util.ParseRange(y.Substring(u + 1)); var h = parsed == null ? null : s.Get(parsed[0], parsed[1]);
                if (h == null || !h.IsConstant) { Notify(h != null && h.Formula != null ? "This cell contains a formula, so it will not be overwritten." : "This cell does not hold a constant number."); return; }
                if (d.Candidates.All(a => a.Cell.FullAddress != h.FullAddress))
                {
                    var identity = Identity.Of(h, true); identity.Cell = h.Detached();
                    d.Candidates.Insert(0, new Candidate { Identity = identity, NewValue = identity.UnitKey == job.Example.UnitKey ? job.NewValue : (double?)null, Warnings = new List<string> { "Added by hand" } });
                    if (d.ResultPlaces.Count == 0) foreach (var t in job.Results) { var x = Matcher.FindResult(t, k, false); if (x.Cell != null) x.Cell = x.Cell.Detached(); d.ResultPlaces.Add(x); }
                }
                manualAddress.Text = ""; ShowCandidates();
            }
            catch (Exception e) { Notify(e.Message); }
        }

        public void Apply()
        {
            int pending = job.Files.Count(d => !d.Decided && !d.Approved && (d.Status == Status.Unsure || d.Status == Status.Strong));
            if (pending > 0 && MessageBox.Show(this, "Files still waiting for a decision: " + pending + ". They will not be changed and will be listed on the \"Skipped files\" sheet. Continue?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            RunWork(() => { using (var h = excel.Calculator()) report = Processor.Apply(job, h, (i, n, name) => Progress("Calculating", i, n, name), () => stop); }, () => { ShowReport(); ShowStep(3); statusText.Text = report.Folder; });
        }

        // ---- step 3
        void BuildStep3()
        {
            var t = Stack(p3); reportSummary.AutoSize = true; reportSummary.MaximumSize = new Size(1060, 0); reportSummary.Font = new Font(Font.FontFamily, 10.5f); reportSummary.Margin = new Padding(0, 0, 0, 8); Put(t, reportSummary);
            Column(reportGrid, "d", "File", 200, false, true); Column(reportGrid, "s", "Result", 170); Column(reportGrid, "e", "Old", 90); Column(reportGrid, "y", "New", 90); Column(reportGrid, "f", "Change", 85); Column(reportGrid, "p", "Change %", 80); Column(reportGrid, "k", "Status", 150); Column(reportGrid, "n", "Note", 170);
            Put(t, reportGrid, true);
            Put(t, Line(MakeButton("Open results workbook", (s, a) => { try { excel.OpenWorkbook(report.File); } catch (Exception x) { Notify(x.Message); } }, true), MakeButton("Open copies folder", (s, a) => Open(report.Folder)), MakeButton("New job", (s, a) => { resultGrid.Rows.Clear(); job.Example = null; newValueBox.Text = ""; identityLabel.Text = "No cell selected yet."; ShowStep(1); })));
        }
        void Open(string y) { try { Process.Start(new ProcessStartInfo(y) { UseShellExecute = true }); } catch (Exception e) { Notify(e.Message); } }
        static string Display(object v) { return v == null ? "" : v is double ? Util.Fmt(Math.Round((double)v, 4)) : v.ToString(); }
        void ShowReport()
        {
            var r = report;
            reportSummary.Text = "Changed copies ready: " + r.Processed + "." + (r.LimitBreaches > 0 ? "   Results that newly exceed their limit: " + r.LimitBreaches + "." : "") + (r.Failed > 0 ? "   Files that failed: " + r.Failed + " (reasons are in the results workbook)." : "") + (r.Stopped ? "   The work was stopped before finishing." : "") +
                "\n" + (r.Untrusted > 0 ? "WARNING: copies with unexpected differences: " + r.Untrusted + ". Do not use them." : "Copy check: no constant or formula changed other than the approved cells.") +
                "\n" + (r.OriginalsUnchanged ? "None of the original files changed." : "WARNING: some original files were changed by someone else during the work. See the results workbook.");
            reportSummary.ForeColor = r.Untrusted > 0 || !r.OriginalsUnchanged ? Color.Firebrick : Color.Black; reportGrid.Rows.Clear();
            foreach (var s in r.Results.Take(2000))
            {
                int i = reportGrid.Rows.Add(s.File, s.Result, Display(s.Old), Display(s.New), Display(s.Diff), s.Percent.HasValue ? Util.FormatPercent((s.Percent.Value * 100).ToString("0.0", Util.Culture)) : "", s.Status, s.Note);
                if (s.Severity >= 2) reportGrid.Rows[i].DefaultCellStyle.BackColor = s.Severity == 4 ? RedFill : YellowFill;
            }
        }
    }
}

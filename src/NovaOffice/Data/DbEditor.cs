using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;
using NovaOffice.UI;

namespace NovaOffice.Data
{
    /// <summary>数据库编辑器：多表、行列编辑、CSV 导入导出、.nvdb 存取。</summary>
    public class DbEditor : UserControl, IEditor
    {
        private DbDocument _db = DbDocument.CreateBlank();
        private int _current;
        private bool _dirty;
        private bool _loading;
        private string _title = "未命名数据库";
        private readonly ListBox _tables;
        private readonly DataGridView _grid;
        private readonly TextBox _filter;
        private readonly Label _summary;
        private readonly Stack<string> _undo = new Stack<string>();
        private readonly Stack<string> _redo = new Stack<string>();
        private string _lastState = "";
        private DateTime _lastPush = DateTime.MinValue;

        public DbEditor()
        {
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            var side = new Panel { Dock = DockStyle.Left, Width = 196, BackColor = Color.FromArgb(247, 248, 250) };
            Controls.Add(side);
            side.Controls.Add(new Label { Text = "数据表", Location = new Point(12, 10), Size = new Size(120, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) });
            _tables = new ListBox
            {
                Location = new Point(10, 32),
                Size = new Size(176, 400),
                Anchor = AnchorStyles.Top | AnchorStyles.Left,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(9f),
                IntegralHeight = false
            };
            _tables.SelectedIndexChanged += TableChanged;
            side.Controls.Add(_tables);
            var addT = new Button { Text = "新建表", Location = new Point(10, 438), Size = new Size(84, 28), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            var delT = new Button { Text = "删除表", Location = new Point(100, 438), Size = new Size(84, 28), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            addT.Click += (s, e) => AddTable();
            delT.Click += (s, e) => DeleteTable();
            side.Controls.Add(addT); side.Controls.Add(delT);
            side.Resize += (s, e) =>
            {
                _tables.Height = Math.Max(80, side.Height - 100);
                addT.Top = side.Height - 40;
                delT.Top = side.Height - 40;
            };

            var main = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
            Controls.Add(main);
            main.BringToFront();

            var bar = new Panel { Dock = DockStyle.Top, Height = 34, BackColor = Color.FromArgb(250, 251, 252) };
            main.Controls.Add(bar);
            bar.Controls.Add(new Label { Text = "筛选", Location = new Point(8, 8), Size = new Size(34, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) });
            _filter = new TextBox { Location = new Point(44, 5), Size = new Size(240, 24), BorderStyle = BorderStyle.FixedSingle, Font = UiScale.UiFont(9f) };
            _filter.TextChanged += (s, e) => ApplyFilter();
            bar.Controls.Add(_filter);

            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersWidth = 44,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                ColumnHeadersHeight = 30,
                RowTemplate = { Height = 26 },
                Font = UiScale.UiFont(9.5f),
                GridColor = Theme.Line2
            };
            _grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(242, 244, 247);
            _grid.EnableHeadersVisualStyles = false;
            _grid.CellValueChanged += CellChanged;
            _grid.RowsAdded += (s, e) => UpdateSummary();
            _grid.RowsRemoved += (s, e) => UpdateSummary();
            _grid.CurrentCellDirtyStateChanged += (s, e) => { if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            main.Controls.Add(_grid);
            _grid.BringToFront();

            var status = new Panel { Dock = DockStyle.Bottom, Height = 26, BackColor = Color.FromArgb(250, 251, 252) };
            main.Controls.Add(status);
            _summary = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(10, 0, 0, 0), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) };
            status.Controls.Add(_summary);

            _lastState = Snapshot();
        }

        public EditorKind Kind { get { return EditorKind.Database; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty; } }
        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }
        public string SuggestedExt { get { return ".nvdb"; } }
        public string DefaultFileName { get { return string.IsNullOrEmpty(_db.Name) ? "未命名数据库" : _db.Name; } }
        public string StatusInfo { get { return "数据库  ·  " + _db.Tables.Count + " 张表  ·  " + CurrentTableRows() + " 行"; } }
        public event EventHandler StateChanged;

        private DbTable Current { get { return _current >= 0 && _current < _db.Tables.Count ? _db.Tables[_current] : null; } }

        private int CurrentTableRows()
        {
            var t = Current;
            return t == null ? 0 : t.Rows.Count;
        }

        public void NewBlank()
        {
            _db = DbDocument.CreateBlank();
            _title = "未命名数据库";
            Apply(_db);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = Snapshot();
            RaiseState();
        }

        public void LoadFile(string path)
        {
            _db = DbDocument.Load(path);
            _title = _db.Name;
            Apply(_db);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = Snapshot();
            RaiseState();
        }

        public void SaveTo(string path)
        {
            CaptureGrid();
            _db.Name = _title;
            DbDocument.Save(_db, path);
            _dirty = false;
            RaiseState();
        }

        public void Undo()
        {
            if (_undo.Count == 0) return;
            _redo.Push(Snapshot());
            Apply(DbDocument.FromXml(_undo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void Redo()
        {
            if (_redo.Count == 0) return;
            _undo.Push(Snapshot());
            Apply(DbDocument.FromXml(_redo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void ZoomIn() { _grid.RowTemplate.Height = Math.Min(52, _grid.RowTemplate.Height + 4); RefreshTable(); }
        public void ZoomOut() { _grid.RowTemplate.Height = Math.Max(20, _grid.RowTemplate.Height - 4); RefreshTable(); }
        public void ResetZoom() { _grid.RowTemplate.Height = 26; RefreshTable(); }
        public void MarkDirty() { _dirty = true; RaiseState(); }

        public void AddTable()
        {
            string name = TextPromptForm.Ask(this, "新建表", "表名", "表" + (_db.Tables.Count + 1), false);
            if (string.IsNullOrEmpty(name)) return;
            CaptureGrid();
            var t = new DbTable { Name = name.Trim() };
            t.Columns.Add("ID"); t.Columns.Add("名称"); t.Columns.Add("数值");
            _db.Tables.Add(t);
            _current = _db.Tables.Count - 1;
            RefreshTableList();
            _tables.SelectedIndex = _current;
            RefreshTable();
            MarkDirty();
        }

        public void DeleteTable()
        {
            if (_db.Tables.Count <= 1 || Current == null) return;
            if (MessageBox.Show(this, "删除表 “" + Current.Name + "”？", "数据库", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            _db.Tables.RemoveAt(_current);
            if (_current >= _db.Tables.Count) _current = _db.Tables.Count - 1;
            RefreshTableList();
            _tables.SelectedIndex = _current;
            RefreshTable();
            MarkDirty();
        }

        public void AddColumn()
        {
            var t = Current; if (t == null) return;
            string name = TextPromptForm.Ask(this, "新建字段", "字段名", "字段" + (t.Columns.Count + 1), false);
            if (string.IsNullOrEmpty(name)) return;
            CaptureGrid();
            t.Columns.Add(name.Trim());
            foreach (var r in t.Rows) r.Add("");
            RefreshTable();
            MarkDirty();
        }

        public void DeleteColumn()
        {
            var t = Current; if (t == null || t.Columns.Count <= 1) return;
            int col = _grid.CurrentCell != null ? _grid.CurrentCell.ColumnIndex : t.Columns.Count - 1;
            if (col < 0) return;
            CaptureGrid();
            t.Columns.RemoveAt(col);
            foreach (var r in t.Rows) if (col < r.Count) r.RemoveAt(col);
            RefreshTable();
            MarkDirty();
        }

        public void AddRow()
        {
            var t = Current; if (t == null) return;
            CaptureGrid();
            _grid.Rows.Add(new object[t.Columns.Count]);
            _loading = true;
            t.Rows.Add(new List<string>(new string[t.Columns.Count]));
            _loading = false;
            _grid.CurrentCell = _grid.Rows[_grid.Rows.Count - 1].Cells[0];
            MarkDirty();
        }

        public void DeleteRow()
        {
            var t = Current; if (t == null) return;
            if (_grid.CurrentRow == null) return;
            int row = _grid.CurrentRow.Index;
            if (row < 0) return;
            CaptureGrid();
            _grid.Rows.RemoveAt(row);
            if (row >= 0 && row < t.Rows.Count) t.Rows.RemoveAt(row);
            MarkDirty();
        }

        public void SortColumn()
        {
            if (_grid.CurrentCell == null) return;
            int col = _grid.CurrentCell.ColumnIndex;
            _grid.Sort(_grid.Columns[col], ListSortDirection.Ascending);
            CaptureGrid();
            MarkDirty();
        }

        public void ImportCsv()
        {
            var t = Current; if (t == null) return;
            using (var dlg = new OpenFileDialog { Filter = "CSV 文件 (*.csv)|*.csv|文本文件 (*.txt)|*.txt", Title = "导入 CSV" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var rows = ParseCsv(File.ReadAllText(dlg.FileName, Encoding.UTF8));
                    if (rows.Count == 0) return;
                    CaptureGrid();
                    int width = rows[0].Count;
                    t.Columns.Clear();
                    for (int i = 0; i < width; i++) t.Columns.Add("列" + (i + 1));
                    t.Rows.Clear();
                    for (int i = 1; i < rows.Count; i++)
                    {
                        var r = rows[i];
                        while (r.Count < width) r.Add("");
                        t.Rows.Add(r);
                    }
                    RefreshTable();
                    MarkDirty();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "导入失败：" + ex.Message, "数据库", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        public void ExportCsv()
        {
            CaptureGrid();
            var t = Current; if (t == null) return;
            using (var dlg = new SaveFileDialog { Filter = "CSV 文件 (*.csv)|*.csv", FileName = t.Name + ".csv", Title = "导出 CSV" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var sb = new StringBuilder();
                    foreach (var c in t.Columns) sb.Append(Csv(c)).Append(",");
                    sb.AppendLine();
                    foreach (var r in t.Rows)
                    {
                        foreach (var c in r) sb.Append(Csv(c)).Append(",");
                        sb.AppendLine();
                    }
                    File.WriteAllText(dlg.FileName, sb.ToString(), new UTF8Encoding(true));
                    MessageBox.Show(this, "已导出：" + dlg.FileName, "数据库", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "导出失败：" + ex.Message, "数据库", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private static string Csv(string s)
        {
            s = s ?? "";
            if (s.IndexOfAny(new char[] { ',', '"', '\r', '\n' }) >= 0) return "\"" + s.Replace("\"", "\"\"") + "\"";
            return s;
        }

        private static List<List<string>> ParseCsv(string text)
        {
            var rows = new List<List<string>>();
            var row = new List<string>();
            var cell = new StringBuilder();
            bool quote = false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (quote)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < text.Length && text[i + 1] == '"') { cell.Append('"'); i++; }
                        else quote = false;
                    }
                    else cell.Append(ch);
                }
                else if (ch == '"') quote = true;
                else if (ch == ',') { row.Add(cell.ToString()); cell.Length = 0; }
                else if (ch == '\n')
                {
                    row.Add(cell.ToString()); cell.Length = 0;
                    rows.Add(row); row = new List<string>();
                }
                else if (ch != '\r') cell.Append(ch);
            }
            if (cell.Length > 0 || row.Count > 0) { row.Add(cell.ToString()); rows.Add(row); }
            return rows;
        }

        private void TableChanged(object sender, EventArgs e)
        {
            if (_loading || _tables.SelectedIndex < 0 || _tables.SelectedIndex == _current) return;
            CaptureGrid();
            _current = _tables.SelectedIndex;
            RefreshTable();
        }

        private void CellChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (_loading || e.RowIndex < 0 || e.ColumnIndex < 0 || e.RowIndex >= _grid.Rows.Count) return;
            var t = Current; if (t == null) return;
            while (t.Rows.Count <= e.RowIndex) t.Rows.Add(new List<string>(new string[t.Columns.Count]));
            var r = t.Rows[e.RowIndex];
            while (r.Count < t.Columns.Count) r.Add("");
            r[e.ColumnIndex] = Convert.ToString(_grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value) ?? "";
            PushUndo();
            _dirty = true;
            UpdateSummary();
            RaiseState();
        }

        private void PushUndo()
        {
            var now = DateTime.Now;
            if ((now - _lastPush).TotalMilliseconds < 700) return;
            _undo.Push(_lastState);
            _redo.Clear();
            while (_undo.Count > 40) { var tmp = new Stack<string>(); while (_undo.Count > 1) tmp.Push(_undo.Pop()); _undo.Pop(); while (tmp.Count > 0) _undo.Push(tmp.Pop()); }
            _lastPush = now;
            _lastState = Snapshot();
        }

        private void CaptureGrid()
        {
            var t = Current; if (t == null || _grid.Columns.Count == 0) return;
            _grid.EndEdit();
            _loading = true;
            t.Rows.Clear();
            foreach (DataGridViewRow gr in _grid.Rows)
            {
                if (gr.IsNewRow) continue;
                var r = new List<string>();
                for (int c = 0; c < t.Columns.Count; c++) r.Add(Convert.ToString(gr.Cells[c].Value) ?? "");
                t.Rows.Add(r);
            }
            _loading = false;
        }

        private void Apply(DbDocument db)
        {
            _loading = true;
            _db = db;
            if (_db.Tables.Count == 0) _db.Tables.Add(new DbTable());
            _current = 0;
            RefreshTableList();
            _tables.SelectedIndex = 0;
            RefreshTable();
            _loading = false;
        }

        private void RefreshTableList()
        {
            _loading = true;
            _tables.Items.Clear();
            foreach (var t in _db.Tables) _tables.Items.Add(t.Name);
            _loading = false;
        }

        private void RefreshTable()
        {
            var t = Current;
            if (t == null) return;
            _loading = true;
            _grid.Rows.Clear();
            _grid.Columns.Clear();
            foreach (var c in t.Columns)
            {
                var col = new DataGridViewTextBoxColumn { HeaderText = c, Name = c, SortMode = DataGridViewColumnSortMode.Automatic };
                _grid.Columns.Add(col);
            }
            foreach (var r in t.Rows)
            {
                var vals = new object[t.Columns.Count];
                for (int i = 0; i < t.Columns.Count; i++) vals[i] = i < r.Count ? r[i] : "";
                _grid.Rows.Add(vals);
            }
            _loading = false;
            UpdateSummary();
        }

        private void ApplyFilter()
        {
            string q = _filter.Text.Trim();
            foreach (DataGridViewRow r in _grid.Rows)
            {
                bool show = q.Length == 0;
                if (!show)
                {
                    foreach (DataGridViewCell c in r.Cells)
                        if ((Convert.ToString(c.Value) ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0) { show = true; break; }
                }
                r.Visible = show;
            }
        }

        private void UpdateSummary()
        {
            var t = Current;
            _summary.Text = t == null ? "" : t.Name + "  ·  " + t.Columns.Count + " 列  ·  " + t.Rows.Count + " 行";
        }

        private string Snapshot()
        {
            CaptureGrid();
            return _db.ToXml();
        }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }
    }
}




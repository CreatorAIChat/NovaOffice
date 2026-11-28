using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>PPT 表格：行列数量与单元格文本。</summary>
    public class PptTableForm : Form
    {
        private readonly NumericUpDown _rows;
        private readonly NumericUpDown _cols;
        private readonly DataGridView _grid;

        public int RowsCount { get { return (int)_rows.Value; } }
        public int ColsCount { get { return (int)_cols.Value; } }

        public string[] Cells
        {
            get
            {
                var list = new List<string>();
                for (int r = 0; r < RowsCount; r++)
                    for (int c = 0; c < ColsCount; c++)
                    {
                        object v = _grid.Rows[r].Cells[c].Value;
                        list.Add(v == null ? "" : Convert.ToString(v));
                    }
                return list.ToArray();
            }
        }

        private PptTableForm(int rows, int cols, string[] cells)
        {
            Text = "PPT 表格";
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(620, 440);
            MinimumSize = new Size(480, 360);
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Controls.Add(new Label { Text = "行", Location = new Point(18, 16), Size = new Size(18, 18), ForeColor = Theme.Muted });
            _rows = new NumericUpDown { Location = new Point(40, 12), Size = new Size(62, 24), Minimum = 1, Maximum = 20, Value = Math.Max(1, rows) };
            Controls.Add(_rows);
            Controls.Add(new Label { Text = "列", Location = new Point(116, 16), Size = new Size(18, 18), ForeColor = Theme.Muted });
            _cols = new NumericUpDown { Location = new Point(138, 12), Size = new Size(62, 24), Minimum = 1, Maximum = 12, Value = Math.Max(1, cols) };
            Controls.Add(_cols);

            Controls.Add(new Label
            {
                Text = "首行为表头。单元格文本可直接双击编辑。",
                Location = new Point(220, 16), Size = new Size(360, 18), ForeColor = Theme.Muted
            });

            _grid = new DataGridView
            {
                Location = new Point(18, 48),
                Size = new Size(ClientSize.Width - 36, 330),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersWidth = 46,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                GridColor = Color.FromArgb(225, 229, 235),
                BorderStyle = BorderStyle.FixedSingle
            };
            Controls.Add(_grid);
            _rows.ValueChanged += delegate { ResizeGrid(rows, cols, cells, true); };
            _cols.ValueChanged += delegate { ResizeGrid(rows, cols, cells, false); };
            ResizeGrid(rows, cols, cells, false);

            var ok = new Button { Text = "确定", Location = new Point(ClientSize.Width - 196, ClientSize.Height - 46), Size = new Size(84, 30), Anchor = AnchorStyles.Bottom | AnchorStyles.Right, DialogResult = DialogResult.OK };
            Controls.Add(ok);
            var cancel = new Button { Text = "取消", Location = new Point(ClientSize.Width - 104, ClientSize.Height - 46), Size = new Size(84, 30), Anchor = AnchorStyles.Bottom | AnchorStyles.Right, DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
        }

        private void ResizeGrid(int rows, int cols, string[] cells, bool rowsChanged)
        {
            int nr = (int)_rows.Value, nc = (int)_cols.Value;
            var old = new List<string>();
            if (_grid.Columns.Count > 0)
            {
                for (int r = 0; r < _grid.Rows.Count; r++)
                    for (int c = 0; c < _grid.Columns.Count; c++)
                    {
                        object v = _grid.Rows[r].Cells[c].Value;
                        old.Add(v == null ? "" : Convert.ToString(v));
                    }
            }
            int or = _grid.Rows.Count, oc = _grid.Columns.Count;
            _grid.Rows.Clear();
            _grid.Columns.Clear();
            for (int c = 0; c < nc; c++)
                _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = SheetName(c), SortMode = DataGridViewColumnSortMode.NotSortable });
            _grid.Rows.Add(nr);
            for (int r = 0; r < nr; r++)
            {
                _grid.Rows[r].HeaderCell.Value = (r + 1).ToString();
                if (r == 0) _grid.Rows[r].DefaultCellStyle.Font = new Font(Font, FontStyle.Bold);
                for (int c = 0; c < nc; c++)
                {
                    string text = "";
                    if (old.Count > 0)
                    {
                        if (r < or && c < oc) text = old[r * oc + c];
                    }
                    else if (cells != null && r * cols + c < cells.Length) text = cells[r * cols + c] ?? "";
                    _grid.Rows[r].Cells[c].Value = text;
                }
            }
        }

        private static string SheetName(int c)
        {
            string s = "";
            int n = c;
            do { s = (char)('A' + n % 26) + s; n = n / 26 - 1; } while (n >= 0);
            return s;
        }

        public static bool Show(Form owner, int rows, int cols, string[] cells, out int outRows, out int outCols, out string[] outCells)
        {
            outRows = rows; outCols = cols; outCells = cells;
            using (var dlg = new PptTableForm(rows, cols, cells))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return false;
                outRows = dlg.RowsCount;
                outCols = dlg.ColsCount;
                outCells = dlg.Cells;
                return true;
            }
        }
    }
}

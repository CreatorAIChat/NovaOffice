using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.UI
{
    /// <summary>自动筛选：选择要保留的唯一值。</summary>
    public class FilterForm : Form
    {
        private readonly CheckedListBox _list;
        private readonly ComboBox _column;
        private readonly SheetModel _sheet;

        public int Column { get { return _column.SelectedIndex; } }

        public List<string> AllowedValues
        {
            get
            {
                var list = new List<string>();
                foreach (object item in _list.CheckedItems)
                {
                    string t = Convert.ToString(item);
                    list.Add(t == "(空白)" ? "" : t);
                }
                return list;
            }
        }

        private FilterForm(SheetModel sheet, int r1, int c1, int r2, int c2, int activeCol)
        {
            _sheet = sheet;
            Text = "自动筛选";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(440, 420);
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Controls.Add(new Label
            {
                Text = "区域 " + SheetUtil.ColumnName(c1) + (r1 + 1) + ":" + SheetUtil.ColumnName(c2) + (r2 + 1),
                Location = new Point(18, 14), Size = new Size(280, 18), ForeColor = Theme.Muted
            });
            Controls.Add(new Label { Text = "筛选列", Location = new Point(18, 46), Size = new Size(64, 18), ForeColor = Theme.Muted });
            _column = new ComboBox { Location = new Point(86, 42), Size = new Size(160, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            for (int c = c1; c <= c2; c++) _column.Items.Add(SheetUtil.ColumnName(c));
            _column.SelectedIndex = Math.Max(0, Math.Min(c2 - c1, activeCol - c1));
            _column.SelectedIndexChanged += delegate { FillValues(); };
            Controls.Add(_column);

            _list = new CheckedListBox
            {
                Location = new Point(18, 84), Size = new Size(404, 268),
                CheckOnClick = true, BorderStyle = BorderStyle.FixedSingle, IntegralHeight = false
            };
            Controls.Add(_list);

            var all = new Button { Text = "全选", Location = new Point(18, 366), Size = new Size(88, 30) };
            all.Click += delegate { for (int i = 0; i < _list.Items.Count; i++) _list.SetItemChecked(i, true); };
            Controls.Add(all);

            var none = new Button { Text = "全不选", Location = new Point(112, 366), Size = new Size(88, 30) };
            none.Click += delegate { for (int i = 0; i < _list.Items.Count; i++) _list.SetItemChecked(i, false); };
            Controls.Add(none);

            var ok = new Button { Text = "确定", Location = new Point(248, 366), Size = new Size(84, 30), DialogResult = DialogResult.OK };
            Controls.Add(ok);
            var cancel = new Button { Text = "取消", Location = new Point(338, 366), Size = new Size(84, 30), DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;

            FillValues();
        }

        private void FillValues()
        {
            _list.Items.Clear();
            int selected = _column.SelectedIndex;
            if (selected < 0) return;
            int col = selected;
            var seen = new List<string>();
            for (int r = 0; r <= _sheet.UsedRows; r++)
            {
                var cell = _sheet.Peek(r, col);
                string v = cell == null ? "" : (cell.Raw ?? "").Trim();
                bool exists = false;
                foreach (string s in seen) if (string.Equals(s, v, StringComparison.OrdinalIgnoreCase)) { exists = true; break; }
                if (!exists) seen.Add(v);
            }
            foreach (string v in seen)
            {
                int idx = _list.Items.Add(v.Length == 0 ? "(空白)" : v);
                _list.SetItemChecked(idx, true);
            }
        }

        public static bool Show(Form owner, SheetModel sheet, int r1, int c1, int r2, int c2, int activeCol, out int column, out List<string> values)
        {
            column = c1;
            values = null;
            if (r2 - r1 < 1) return false;
            using (var dlg = new FilterForm(sheet, r1, c1, r2, c2, activeCol))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return false;
                column = c1 + dlg._column.SelectedIndex;
                values = dlg.AllowedValues;
                return true;
            }
        }
    }
}

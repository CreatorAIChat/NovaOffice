using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.UI
{
    /// <summary>透视表字段与汇总方式设置。</summary>
    public class PivotForm : NovaDialogForm
    {
        private readonly ComboBox _row;
        private readonly ComboBox _col;
        private readonly ComboBox _val;
        private readonly ComboBox _agg;
        private readonly TextBox _title;
        private readonly int _c1;

        public int RowField { get { return _row.SelectedIndex + _c1; } }
        public int ColField { get { return _col.SelectedIndex <= 0 ? -1 : _col.SelectedIndex - 1 + _c1; } }
        public int ValueField { get { return _val.SelectedIndex + _c1; } }
        public PivotAgg Agg { get { return (PivotAgg)_agg.SelectedIndex; } }
        public string PivotTitle { get { return _title.Text.Trim(); } }

        private PivotForm(string range, string[] fields, SheetPivot p)
            : base("透视表", new Size(500, 350))
        {
            _c1 = p.C1;
            Text = "透视表 · " + range;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label { Text = "数据区域", Location = new Point(18, 16), Size = new Size(72, 18), ForeColor = Theme.Muted });
            Body.Controls.Add(new Label { Text = range, Location = new Point(96, 16), Size = new Size(370, 18), ForeColor = Theme.Ink });

            Body.Controls.Add(new Label { Text = "标题", Location = new Point(18, 50), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _title = new TextBox { Location = new Point(96, 46), Size = new Size(370, 24), BorderStyle = BorderStyle.FixedSingle, Text = p.Title ?? "" };
            Body.Controls.Add(_title);

            Body.Controls.Add(new Label { Text = "行字段", Location = new Point(18, 88), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _row = new ComboBox { Location = new Point(96, 84), Size = new Size(170, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _row.Items.AddRange(fields);
            _row.SelectedIndex = Math.Max(0, Math.Min(fields.Length - 1, p.RowField - p.C1));
            Body.Controls.Add(_row);

            Body.Controls.Add(new Label { Text = "列字段", Location = new Point(286, 88), Size = new Size(62, 18), ForeColor = Theme.Muted });
            _col = new ComboBox { Location = new Point(352, 84), Size = new Size(114, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _col.Items.Add("（无）");
            _col.Items.AddRange(fields);
            _col.SelectedIndex = p.ColField < 0 ? 0 : Math.Max(0, Math.Min(fields.Length, p.ColField - p.C1 + 1));
            Body.Controls.Add(_col);

            Body.Controls.Add(new Label { Text = "值字段", Location = new Point(18, 126), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _val = new ComboBox { Location = new Point(96, 122), Size = new Size(170, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _val.Items.AddRange(fields);
            _val.SelectedIndex = Math.Max(0, Math.Min(fields.Length - 1, (p.ValueField < 0 ? p.C2 : p.ValueField) - p.C1));
            Body.Controls.Add(_val);

            Body.Controls.Add(new Label { Text = "汇总", Location = new Point(286, 126), Size = new Size(62, 18), ForeColor = Theme.Muted });
            _agg = new ComboBox { Location = new Point(352, 122), Size = new Size(114, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _agg.Items.AddRange(new object[] { "求和", "计数", "平均值", "最大值", "最小值" });
            _agg.SelectedIndex = (int)p.Agg;
            Body.Controls.Add(_agg);

            Body.Controls.Add(new Label
            {
                Text = "透视表会读取首行表头，按行字段分组；设置列字段后生成交叉汇总，否则只显示单列汇总。修改源数据后点「刷新透视表」即可重算。",
                Location = new Point(18, 164),
                Size = new Size(450, 62),
                ForeColor = Theme.Muted
            });

            var ok = new Button { Text = "确定", Location = new Point(286, 300), Size = new Size(86, 32), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(380, 300), Size = new Size(86, 32), DialogResult = DialogResult.Cancel };
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
        }

        public static bool Show(IWin32Window owner, SheetModel sh, CalcEngine calc, int r1, int c1, int r2, int c2, SheetPivot current,
            out SheetPivot result)
        {
            result = null;
            string[] fields = new string[Math.Abs(c2 - c1) + 1];
            int cc1 = Math.Min(c1, c2);
            for (int i = 0; i < fields.Length; i++)
            {
                int c = cc1 + i;
                string name = "";
                try { name = (calc.Display(sh, Math.Max(0, Math.Min(r1, r2)), c) ?? "").Trim(); } catch { }
                if (name.Length == 0) name = SheetUtil.ColumnName(c);
                fields[i] = name;
            }
            var proto = current ?? new SheetPivot
            {
                R1 = Math.Min(r1, r2), R2 = Math.Max(r1, r2), C1 = Math.Min(c1, c2), C2 = Math.Max(c1, c2),
                RowField = Math.Min(c1, c2), ColField = -1, ValueField = Math.Max(c1, c2)
            };
            using (var f = new PivotForm(SheetUtil.ColumnName(Math.Min(c1, c2)) + (Math.Min(r1, r2) + 1) + ":" +
                SheetUtil.ColumnName(Math.Max(c1, c2)) + (Math.Max(r1, r2) + 1), fields, proto))
            {
                if (f.ShowDialog(owner) != DialogResult.OK) return false;
                var p = new SheetPivot
                {
                    Title = string.IsNullOrWhiteSpace(f.PivotTitle) ? "NOVA 透视表" : f.PivotTitle,
                    R1 = Math.Min(r1, r2), R2 = Math.Max(r1, r2), C1 = Math.Min(c1, c2), C2 = Math.Max(c1, c2),
                    RowField = f.RowField, ColField = f.ColField, ValueField = f.ValueField, Agg = f.Agg,
                    AnchorRow = current == null ? Math.Min(r1, r2) : current.AnchorRow,
                    AnchorCol = current == null ? (Math.Max(c1, c2) + 2) : current.AnchorCol,
                    Width = current == null ? 560 : current.Width,
                    Height = current == null ? 340 : current.Height
                };
                result = p;
                return true;
            }
        }
    }
}

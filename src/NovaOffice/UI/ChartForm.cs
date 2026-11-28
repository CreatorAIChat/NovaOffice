using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.UI
{
    /// <summary>Excel 图表类型 / 标题 / 图例设置；数据区域由创建时的选区决定。</summary>
    public class ChartForm : Form
    {
        private readonly ComboBox _kind;
        private readonly TextBox _title;
        private readonly CheckBox _legend;

        public SheetChartKind Kind { get { return (SheetChartKind)_kind.SelectedIndex; } }
        public string ChartTitle { get { return _title.Text.Trim(); } }
        public bool ShowLegend { get { return _legend.Checked; } }

        private ChartForm(string range, SheetChartKind kind, string title, bool legend)
        {
            Text = "插入图表 · " + range;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(460, 260);
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Controls.Add(new Label { Text = "数据区域", Location = new Point(18, 16), Size = new Size(72, 18), ForeColor = Theme.Muted });
            Controls.Add(new Label { Text = range, Location = new Point(96, 16), Size = new Size(340, 18), ForeColor = Theme.Ink });

            Controls.Add(new Label { Text = "图表类型", Location = new Point(18, 54), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _kind = new ComboBox { Location = new Point(96, 50), Size = new Size(180, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _kind.Items.AddRange(new object[] { "柱形图", "条形图", "折线图", "饼图", "面积图" });
            _kind.SelectedIndex = (int)kind;
            Controls.Add(_kind);

            Controls.Add(new Label { Text = "标题", Location = new Point(18, 94), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _title = new TextBox { Location = new Point(96, 90), Size = new Size(340, 24), BorderStyle = BorderStyle.FixedSingle, Text = title ?? "" };
            Controls.Add(_title);

            _legend = new CheckBox { Text = "显示图例", Location = new Point(96, 128), Size = new Size(140, 22), Checked = legend };
            Controls.Add(_legend);
            Controls.Add(new Label
            {
                Text = "图表与选区数据实时联动：修改单元格后，图表会在编辑区和导出的 XLSX 中同步更新。",
                Location = new Point(18, 160),
                Size = new Size(420, 42),
                ForeColor = Theme.Muted
            });

            var ok = new Button { Text = "确定", Location = new Point(262, 214), Size = new Size(86, 30), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(350, 214), Size = new Size(86, 30), DialogResult = DialogResult.Cancel };
            Controls.Add(ok); Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        public static DialogResult Show(IWin32Window owner, string range, SheetChartKind kind, string title, bool legend,
            out SheetChartKind resultKind, out string resultTitle, out bool resultLegend)
        {
            using (var f = new ChartForm(range, kind, title, legend))
            {
                var r = f.ShowDialog(owner);
                resultKind = f.Kind;
                resultTitle = f.ChartTitle;
                resultLegend = f.ShowLegend;
                return r;
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>PPT 图表：类型、标题、分类与数值，图表数据保存在 PPTX 内。</summary>
    public class PptChartForm : NovaDialogForm
    {
        private readonly ComboBox _kind;
        private readonly TextBox _title;
        private readonly TextBox _cats;
        private readonly TextBox _vals;
        private readonly CheckBox _legend;

        public PptChartKind Kind { get { return (PptChartKind)_kind.SelectedIndex; } }
        public string ChartTitle { get { return _title.Text.Trim(); } }
        public bool Legend { get { return _legend.Checked; } }
        public List<string> Categories { get { return ParseCats(_cats.Text); } }
        public List<double> Values { get { return ParseVals(_vals.Text); } }

        private PptChartForm(ShEle current)
            : base("PPT 图表", new Size(560, 460))
        {
            Text = current == null ? "插入图表" : "编辑图表";
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label { Text = "图表类型", Location = new Point(18, 16), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _kind = new ComboBox { Location = new Point(96, 12), Size = new Size(180, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _kind.Items.AddRange(new object[] { "柱形图", "条形图", "折线图", "饼图", "面积图" });
            _kind.SelectedIndex = current == null ? 0 : (int)current.ChartKind;
            Body.Controls.Add(_kind);

            Body.Controls.Add(new Label { Text = "标题", Location = new Point(18, 54), Size = new Size(72, 18), ForeColor = Theme.Muted });
            _title = new TextBox { Location = new Point(96, 50), Size = new Size(440, 24), BorderStyle = BorderStyle.FixedSingle, Text = current == null ? "NOVA 图表" : current.ChartTitle };
            Body.Controls.Add(_title);

            Body.Controls.Add(new Label { Text = "分类（每行一个）", Location = new Point(18, 92), Size = new Size(120, 18), ForeColor = Theme.Muted });
            _cats = new TextBox
            {
                Location = new Point(18, 114), Size = new Size(250, 220), Multiline = true, ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Text = current == null ? "第一季度\r\n第二季度\r\n第三季度\r\n第四季度" : JoinCats(current.ChartCats)
            };
            Body.Controls.Add(_cats);

            Body.Controls.Add(new Label { Text = "数值（每行一个）", Location = new Point(286, 92), Size = new Size(120, 18), ForeColor = Theme.Muted });
            _vals = new TextBox
            {
                Location = new Point(286, 114), Size = new Size(250, 220), Multiline = true, ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Text = current == null ? "128\r\n156\r\n142\r\n188" : JoinVals(current.ChartVals)
            };
            Body.Controls.Add(_vals);

            _legend = new CheckBox { Text = "显示图例", Location = new Point(18, 346), Size = new Size(120, 22), Checked = current == null || current.ChartLegend };
            Body.Controls.Add(_legend);
            Body.Controls.Add(new Label
            {
                Text = "图表写入标准 PPTX chart 部件，可在 PowerPoint 中显示；NOVA 内可随时重新编辑数据并保存。",
                Location = new Point(150, 346), Size = new Size(390, 38), ForeColor = Theme.Muted
            });

            var ok = new Button { Text = "确定", Location = new Point(360, 406), Size = new Size(86, 30), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(450, 406), Size = new Size(86, 30), DialogResult = DialogResult.Cancel };
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private static string JoinCats(List<string> cats)
        {
            var sb = new System.Text.StringBuilder();
            foreach (var c in cats) { if (sb.Length > 0) sb.Append("\r\n"); sb.Append(c); }
            return sb.ToString();
        }

        private static string JoinVals(List<double> vals)
        {
            var sb = new System.Text.StringBuilder();
            foreach (var v in vals) { if (sb.Length > 0) sb.Append("\r\n"); sb.Append(v.ToString("0.##", CultureInfo.InvariantCulture)); }
            return sb.ToString();
        }

        private static List<string> ParseCats(string text)
        {
            var list = new List<string>();
            foreach (string raw in (text ?? "").Replace("\r", "").Split('\n'))
                if (raw.Trim().Length > 0) list.Add(raw.Trim());
            return list;
        }

        private static List<double> ParseVals(string text)
        {
            var list = new List<double>();
            foreach (string raw in (text ?? "").Replace("\r", "").Split('\n'))
            {
                double v;
                if (double.TryParse(raw.Trim().Replace(",", ""), NumberStyles.Any, CultureInfo.CurrentCulture, out v) ||
                    double.TryParse(raw.Trim().Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out v))
                    list.Add(v);
            }
            return list;
        }

        public static DialogResult Show(IWin32Window owner, ShEle current, out PptChartKind kind, out string title,
            out bool legend, out List<string> cats, out List<double> vals)
        {
            using (var f = new PptChartForm(current))
            {
                var r = f.ShowDialog(owner);
                kind = f.Kind; title = f.ChartTitle; legend = f.Legend;
                cats = f.Categories; vals = f.Values;
                return r;
            }
        }
    }
}

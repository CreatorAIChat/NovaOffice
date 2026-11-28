using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.UI
{
    /// <summary>条件格式规则编辑：大于/小于/区间/等于/包含文本/重复值/色阶/数据条。</summary>
    public class ConditionalForm : NovaDialogForm
    {
        private readonly ComboBox _kind;
        private readonly TextBox _v1;
        private readonly TextBox _v2;
        private readonly TextBox _text;
        private readonly ComboBox _color;
        private readonly Label _hint;

        private ConditionalForm(SheetConditional existing, string range)
            : base("条件格式", new Size(520, 272))
        {
            Text = "条件格式";
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label
            {
                Text = "应用到选区：" + range,
                ForeColor = Theme.Muted,
                Location = new Point(20, 12),
                Size = new Size(480, 20),
                Font = UiScale.UiFont(8.5f)
            });

            Body.Controls.Add(LabelAt("规则类型", 20, 38));
            _kind = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(20, 60),
                Size = new Size(220, 26)
            };
            _kind.Items.AddRange(new object[] { "大于", "小于", "区间（包含两端）", "等于", "包含文本", "重复值", "色阶", "数据条" });
            _kind.SelectedIndex = existing == null ? 0 : KindIndex(existing.Kind);
            Body.Controls.Add(_kind);

            Body.Controls.Add(LabelAt("数值 1", 260, 38));
            _v1 = BoxAt(existing == null ? "" : existing.Value1.ToString("0.##"), 260, 60, 90);
            Body.Controls.Add(_v1);
            Body.Controls.Add(LabelAt("数值 2（区间用）", 360, 38));
            _v2 = BoxAt(existing == null ? "" : existing.Value2.ToString("0.##"), 360, 60, 90);
            Body.Controls.Add(_v2);

            Body.Controls.Add(LabelAt("包含文本", 20, 94));
            _text = BoxAt(existing == null ? "" : existing.Text, 20, 116, 220);
            Body.Controls.Add(_text);

            Body.Controls.Add(LabelAt("填充颜色", 260, 94));
            _color = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(260, 116),
                Size = new Size(190, 26)
            };
            _color.Items.AddRange(new object[] { "浅红", "浅黄", "浅绿", "浅蓝", "浅紫", "橙色" });
            _color.SelectedIndex = 0;
            Body.Controls.Add(_color);

            _hint = new Label
            {
                Text = "色阶会根据数值自动红-黄-绿渐变；数据条按数值比例绘制。",
                ForeColor = Theme.Muted,
                Location = new Point(22, 152),
                Size = new Size(476, 34),
                Font = UiScale.UiFont(8.3f)
            };
            Body.Controls.Add(_hint);

            var ok = new Button
            {
                Text = Lang.S("确定"),
                DialogResult = DialogResult.OK,
                Location = new Point(336, 228),
                Size = new Size(76, 30)
            };
            var cancel = new Button
            {
                Text = Lang.S("取消"),
                DialogResult = DialogResult.Cancel,
                Location = new Point(420, 228),
                Size = new Size(76, 30)
            };
            Body.Controls.Add(ok);
            Body.Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private Label LabelAt(string text, int x, int y)
        {
            int w = Body == null ? 220 : Math.Min(220, Math.Max(80, Body.Width - x - 12));
            return new Label { Text = text, ForeColor = Theme.Text, Location = new Point(x, y), Size = new Size(w, 20) };
        }

        private static TextBox BoxAt(string text, int x, int y, int w)
        {
            return new TextBox
            {
                Text = text ?? "",
                Location = new Point(x, y),
                Size = new Size(w, 24),
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(10f)
            };
        }

        private static int KindIndex(CondFmtKind kind)
        {
            switch (kind)
            {
                case CondFmtKind.Less: return 1;
                case CondFmtKind.Between: return 2;
                case CondFmtKind.Equal: return 3;
                case CondFmtKind.ContainsText: return 4;
                case CondFmtKind.Duplicate: return 5;
                case CondFmtKind.ColorScale: return 6;
                case CondFmtKind.DataBar: return 7;
                default: return 0;
            }
        }

        private static CondFmtKind IndexKind(int index)
        {
            switch (index)
            {
                case 1: return CondFmtKind.Less;
                case 2: return CondFmtKind.Between;
                case 3: return CondFmtKind.Equal;
                case 4: return CondFmtKind.ContainsText;
                case 5: return CondFmtKind.Duplicate;
                case 6: return CondFmtKind.ColorScale;
                case 7: return CondFmtKind.DataBar;
                default: return CondFmtKind.Greater;
            }
        }

        private static Color ColorAt(int index)
        {
            switch (index)
            {
                case 1: return Color.FromArgb(255, 255, 235, 156);
                case 2: return Color.FromArgb(255, 198, 239, 206);
                case 3: return Color.FromArgb(255, 189, 215, 238);
                case 4: return Color.FromArgb(255, 225, 213, 231);
                case 5: return Color.FromArgb(255, 252, 213, 180);
                default: return Color.FromArgb(255, 255, 199, 206);
            }
        }

        public static bool Show(IWin32Window owner, string range, out CondFmtKind kind,
            out double value1, out double value2, out string text, out Color color)
        {
            using (var f = new ConditionalForm(null, range))
            {
                bool ok = f.ShowDialog(owner) == DialogResult.OK;
                kind = IndexKind(f._kind.SelectedIndex);
                double.TryParse(f._v1.Text.Trim(), out value1);
                double.TryParse(f._v2.Text.Trim(), out value2);
                text = f._text.Text.Trim();
                color = ColorAt(f._color.SelectedIndex);
                return ok;
            }
        }
    }
}

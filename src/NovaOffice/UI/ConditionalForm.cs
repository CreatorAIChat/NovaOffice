using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.UI
{
    /// <summary>条件格式规则编辑：大于/小于/区间/等于/包含文本/重复值/色阶/数据条。</summary>
    public class ConditionalForm : Form
    {
        private readonly ComboBox _kind;
        private readonly TextBox _v1;
        private readonly TextBox _v2;
        private readonly TextBox _text;
        private readonly ComboBox _color;
        private readonly Label _hint;

        private ConditionalForm(SheetConditional existing, string range)
        {
            Text = "条件格式";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(520, 318);
            BackColor = Color.FromArgb(248, 250, 252);
            Font = UiScale.UiFont(9.5f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var head = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Theme.Ink };
            Controls.Add(head);
            head.Controls.Add(new Label
            {
                Text = "NOVA  ·  条件格式",
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                Font = UiScale.UiFont(10.5f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0)
            });

            Controls.Add(new Label
            {
                Text = "应用到选区：" + range,
                ForeColor = Theme.Muted,
                Location = new Point(20, 58),
                Size = new Size(480, 20),
                Font = UiScale.UiFont(8.5f)
            });

            Controls.Add(LabelAt("规则类型", 20, 84));
            _kind = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(20, 106),
                Size = new Size(220, 26)
            };
            _kind.Items.AddRange(new object[] { "大于", "小于", "区间（包含两端）", "等于", "包含文本", "重复值", "色阶", "数据条" });
            _kind.SelectedIndex = existing == null ? 0 : KindIndex(existing.Kind);
            Controls.Add(_kind);

            Controls.Add(LabelAt("数值 1", 260, 84));
            _v1 = BoxAt(existing == null ? "" : existing.Value1.ToString("0.##"), 260, 106, 90);
            Controls.Add(_v1);
            Controls.Add(LabelAt("数值 2（区间用）", 360, 84));
            _v2 = BoxAt(existing == null ? "" : existing.Value2.ToString("0.##"), 360, 106, 90);
            Controls.Add(_v2);

            Controls.Add(LabelAt("包含文本", 20, 140));
            _text = BoxAt(existing == null ? "" : existing.Text, 20, 162, 220);
            Controls.Add(_text);

            Controls.Add(LabelAt("填充颜色", 260, 140));
            _color = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(260, 162),
                Size = new Size(190, 26)
            };
            _color.Items.AddRange(new object[] { "浅红", "浅黄", "浅绿", "浅蓝", "浅紫", "橙色" });
            _color.SelectedIndex = 0;
            Controls.Add(_color);

            _hint = new Label
            {
                Text = "色阶会根据数值自动红-黄-绿渐变；数据条按数值比例绘制。",
                ForeColor = Theme.Muted,
                Location = new Point(22, 198),
                Size = new Size(476, 34),
                Font = UiScale.UiFont(8.3f)
            };
            Controls.Add(_hint);

            var ok = new Button
            {
                Text = Lang.S("确定"),
                DialogResult = DialogResult.OK,
                Location = new Point(336, 274),
                Size = new Size(76, 30),
                FlatStyle = FlatStyle.System
            };
            var cancel = new Button
            {
                Text = Lang.S("取消"),
                DialogResult = DialogResult.Cancel,
                Location = new Point(420, 274),
                Size = new Size(76, 30),
                FlatStyle = FlatStyle.System
            };
            Controls.Add(ok);
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private static Label LabelAt(string text, int x, int y)
        {
            return new Label { Text = text, ForeColor = Theme.Text, Location = new Point(x, y), Size = new Size(220, 20) };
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

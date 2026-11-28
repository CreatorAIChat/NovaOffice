using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.UI
{
    /// <summary>数据验证：列表 / 整数 / 数值 / 日期 / 文本长度 / 自定义公式。</summary>
    public class ValidationForm : NovaDialogForm
    {
        private readonly ComboBox _kind;
        private readonly ComboBox _op;
        private readonly TextBox _value1;
        private readonly TextBox _value2;
        private readonly TextBox _options;
        private readonly Label _hint;

        public ValidationKind Kind { get { return (ValidationKind)_kind.SelectedIndex; } }
        public ValidationOp Op { get { return (ValidationOp)_op.SelectedIndex; } }
        public string Value1 { get { return _value1.Text.Trim(); } }
        public string Value2 { get { return _value2.Text.Trim(); } }
        public string Options { get { return _options.Text; } }

        private ValidationForm(string cell, SheetValidation current)
            : base("数据验证", new Size(500, 370))
        {
            Text = "数据验证 · " + cell;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label { Text = "验证类型", Location = new Point(18, 16), Size = new Size(70, 18), ForeColor = Theme.Muted });
            _kind = new ComboBox { Location = new Point(96, 12), Size = new Size(180, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _kind.Items.AddRange(new object[] { "列表选项", "整数", "数值", "日期", "文本长度", "自定义公式" });
            _kind.SelectedIndex = current == null ? 0 : (int)current.Kind;
            _kind.SelectedIndexChanged += (s, e) => Sync();
            Body.Controls.Add(_kind);

            Body.Controls.Add(new Label { Text = "条件", Location = new Point(296, 16), Size = new Size(48, 18), ForeColor = Theme.Muted });
            _op = new ComboBox { Location = new Point(344, 12), Size = new Size(138, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _op.Items.AddRange(new object[] { "介于", "不介于", "大于", "小于", "等于", "不等于" });
            _op.SelectedIndex = current == null ? 0 : (int)current.Op;
            _op.SelectedIndexChanged += (s, e) => Sync();
            Body.Controls.Add(_op);

            Body.Controls.Add(new Label { Text = "值 / 下限", Location = new Point(18, 56), Size = new Size(78, 18), ForeColor = Theme.Muted });
            _value1 = new TextBox { Location = new Point(96, 52), Size = new Size(180, 24), BorderStyle = BorderStyle.FixedSingle };
            _value1.Text = current == null ? "" : current.Value1;
            Body.Controls.Add(_value1);

            Body.Controls.Add(new Label { Text = "上限", Location = new Point(296, 56), Size = new Size(48, 18), ForeColor = Theme.Muted });
            _value2 = new TextBox { Location = new Point(344, 52), Size = new Size(138, 24), BorderStyle = BorderStyle.FixedSingle };
            _value2.Text = current == null ? "" : current.Value2;
            Body.Controls.Add(_value2);

            Body.Controls.Add(new Label { Text = "列表选项", Location = new Point(18, 94), Size = new Size(78, 18), ForeColor = Theme.Muted });
            _options = new TextBox
            {
                Location = new Point(96, 90),
                Size = new Size(386, 78),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Text = current == null ? "" : string.Join(",", current.Options.ToArray())
            };
            Body.Controls.Add(_options);
            Body.Controls.Add(new Label { Text = "用逗号分隔，最多 30 项；列表模式下生效。", Location = new Point(96, 170), Size = new Size(360, 18), ForeColor = Theme.Muted });

            _hint = new Label
            {
                Location = new Point(18, 202),
                Size = new Size(464, 72),
                ForeColor = Theme.Muted,
                Text = "日期可填 2026-01-01；自定义公式可填 =AND(A1>0,A1<100)，公式只写入文件，编辑时不做强制拦截。"
            };
            Body.Controls.Add(_hint);

            var ok = new Button { Text = "应用验证", Location = new Point(378, 300), Size = new Size(100, 32), DialogResult = DialogResult.OK };
            var del = new Button { Text = "清除验证", Location = new Point(190, 300), Size = new Size(94, 32), DialogResult = DialogResult.Abort };
            var cancel = new Button { Text = "取消", Location = new Point(284, 300), Size = new Size(84, 32), DialogResult = DialogResult.Cancel };
            Body.Controls.Add(ok); Body.Controls.Add(del); Body.Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
            Sync();
        }

        private void Sync()
        {
            int k = _kind.SelectedIndex;
            bool list = k == 0;
            bool custom = k == 5;
            bool range = !custom && (_op.SelectedIndex == 0 || _op.SelectedIndex == 1);
            _op.Enabled = !list && !custom;
            _value1.Enabled = !list;
            _value2.Enabled = range && !list;
            _options.Enabled = list;
            if (list)
                _hint.Text = "列表模式下，单元格只允许输入下面列出的选项；留空并点击“清除验证”可移除。";
            else if (custom)
                _hint.Text = "自定义公式：例如 =AND(A1>0,A1<100)。公式写入 XLSX，编辑时不做强制拦截。";
            else if (k == 3)
                _hint.Text = "日期可填 2026-01-01 或 Excel 日期序号；条件为“介于/不介于”时需填上下限。";
            else
                _hint.Text = "整数要求无小数；文本长度按字符数比较；条件为“介于/不介于”时需填上下限。";
        }

        public static DialogResult Show(IWin32Window owner, string cell, SheetValidation current,
            out ValidationKind kind, out ValidationOp op, out string value1, out string value2, out string options)
        {
            using (var f = new ValidationForm(cell, current))
            {
                var r = f.ShowDialog(owner);
                kind = f.Kind; op = f.Op; value1 = f.Value1; value2 = f.Value2; options = f.Options;
                return r;
            }
        }
    }
}

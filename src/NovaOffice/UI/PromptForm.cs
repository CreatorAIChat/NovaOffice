using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>轻量输入框：用于表格行列数、字号、工作表名等参数型操作。</summary>
    public class PromptForm : NovaDialogForm
    {
        private readonly TextBox _box;
        private readonly Label _hint;

        private PromptForm(string title, string prompt, string initial, string hint)
            : base(title, new Size(430, 142))
        {
            Text = title;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            Body.Controls.Add(new Label
            {
                Text = prompt,
                ForeColor = Theme.Text,
                Location = new Point(20, 16),
                Size = new Size(390, 22)
            });

            _box = new TextBox
            {
                Text = initial ?? "",
                Location = new Point(22, 42),
                Width = 386,
                Font = UiScale.UiFont(10.5f),
                BorderStyle = BorderStyle.FixedSingle
            };
            _box.SelectAll();
            Body.Controls.Add(_box);

            _hint = new Label
            {
                Text = hint ?? "",
                ForeColor = Theme.Muted,
                Location = new Point(22, 70),
                Size = new Size(386, 18),
                Font = UiScale.UiFont(8.5f)
            };
            Body.Controls.Add(_hint);

            var ok = new Button
            {
                Text = Lang.S("确定"),
                DialogResult = DialogResult.OK,
                Location = new Point(246, 98),
                Size = new Size(76, 30)
            };
            var cancel = new Button
            {
                Text = Lang.S("取消"),
                DialogResult = DialogResult.Cancel,
                Location = new Point(330, 98),
                Size = new Size(76, 30)
            };
            Body.Controls.Add(ok);
            Body.Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        public static bool Show(IWin32Window owner, string title, string prompt, string initial, string hint, out string value)
        {
            using (var f = new PromptForm(title, prompt, initial, hint))
            {
                bool ok = f.ShowDialog(owner) == DialogResult.OK;
                value = ok ? f._box.Text.Trim() : null;
                return ok;
            }
        }
    }
}

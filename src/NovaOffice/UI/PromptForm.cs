using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>轻量输入框：用于表格行列数、字号、工作表名等参数型操作。</summary>
    public class PromptForm : Form
    {
        private readonly TextBox _box;
        private readonly Label _hint;

        private PromptForm(string title, string prompt, string initial, string hint)
        {
            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(430, 188);
            BackColor = Color.FromArgb(248, 250, 252);
            Font = UiScale.UiFont(9.5f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var header = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Theme.Ink };
            Controls.Add(header);
            header.Controls.Add(new Label
            {
                Text = "NOVA  ·  " + title,
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                Font = UiScale.UiFont(10.5f, FontStyle.Bold),
                AutoSize = false,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0)
            });

            var label = new Label
            {
                Text = prompt,
                ForeColor = Theme.Text,
                Location = new Point(20, 62),
                Size = new Size(390, 22)
            };
            Controls.Add(label);

            _box = new TextBox
            {
                Text = initial ?? "",
                Location = new Point(22, 88),
                Width = 386,
                Font = UiScale.UiFont(10.5f),
                BorderStyle = BorderStyle.FixedSingle
            };
            _box.SelectAll();
            Controls.Add(_box);

            _hint = new Label
            {
                Text = hint ?? "",
                ForeColor = Theme.Muted,
                Location = new Point(22, 116),
                Size = new Size(386, 18),
                Font = UiScale.UiFont(8.5f)
            };
            Controls.Add(_hint);

            var ok = new Button
            {
                Text = Lang.S("确定"),
                DialogResult = DialogResult.OK,
                Location = new Point(246, 144),
                Size = new Size(76, 30),
                FlatStyle = FlatStyle.System
            };
            var cancel = new Button
            {
                Text = Lang.S("取消"),
                DialogResult = DialogResult.Cancel,
                Location = new Point(330, 144),
                Size = new Size(76, 30),
                FlatStyle = FlatStyle.System
            };
            Controls.Add(ok);
            Controls.Add(cancel);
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

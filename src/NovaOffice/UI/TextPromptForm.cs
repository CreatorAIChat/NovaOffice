using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>轻量单行/多行文本输入框（与 PromptForm 参数输入框区分，用于对象文字内容）。</summary>
    public class TextPromptForm : Form
    {
        private readonly TextBox _box;
        public string Value { get { return _box.Text; } }

        private TextPromptForm(string title, string label, string value, bool multiline)
        {
            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(400, multiline ? 230 : 132);
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);
            Controls.Add(new Label { Text = label, Location = new Point(18, 14), Size = new Size(360, 20), ForeColor = Theme.Muted });
            _box = new TextBox
            {
                Location = new Point(18, 38),
                Size = new Size(364, multiline ? 120 : 24),
                Multiline = multiline,
                ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None,
                Text = value ?? "",
                BorderStyle = BorderStyle.FixedSingle
            };
            Controls.Add(_box);
            var ok = new Button { Text = "确定", Location = new Point(204, multiline ? 184 : 84), Size = new Size(84, 30), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(298, multiline ? 184 : 84), Size = new Size(84, 30), DialogResult = DialogResult.Cancel };
            Controls.Add(ok); Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
            Shown += (s, e) => { _box.SelectAll(); _box.Focus(); };
        }

        public static string Ask(IWin32Window owner, string title, string label, string value, bool multiline)
        {
            using (var f = new TextPromptForm(title, label, value, multiline))
                return f.ShowDialog(owner) == DialogResult.OK ? f.Value : null;
        }
    }
}

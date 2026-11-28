using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>通用查找/替换窗口。查找、替换、全部替换都直接调用当前编辑器的真实实现。</summary>
    public class FindReplaceForm : Form
    {
        private readonly TextBox _find;
        private readonly TextBox _replace;
        private readonly CheckBox _case;
        private readonly Label _status;

        public Func<string, bool, bool> FindNextHandler;
        public Func<string, string, bool, bool> ReplaceOneHandler;
        public Func<string, string, bool, int> ReplaceAllHandler;

        public FindReplaceForm(bool withReplace)
        {
            Text = Lang.S(withReplace ? "查找与替换" : "查找");
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(468, withReplace ? 276 : 216);
            BackColor = Color.FromArgb(248, 250, 252);
            Font = UiScale.UiFont(9.5f);
            KeyPreview = true;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var header = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Theme.Ink };
            Controls.Add(header);
            header.Controls.Add(new Label
            {
                Text = "NOVA  ·  " + Lang.S(withReplace ? "查找与替换" : "查找"),
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                Font = UiScale.UiFont(10.5f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0)
            });

            Controls.Add(MakeLabel(Lang.S("查找内容"), 62));
            _find = MakeBox(88);
            Controls.Add(_find);

            int replaceY = 0;
            if (withReplace)
            {
                Controls.Add(MakeLabel(Lang.S("替换为"), 126));
                _replace = MakeBox(152);
                Controls.Add(_replace);
                replaceY = 64;
            }

            _case = new CheckBox
            {
                Text = Lang.S("区分大小写"),
                Location = new Point(22, 126 + replaceY),
                Size = new Size(150, 24),
                ForeColor = Theme.Text,
                BackColor = Color.Transparent
            };
            Controls.Add(_case);

            int by = withReplace ? 234 : 176;
            int statusY = withReplace ? 210 : 152;
            var findBtn = MakeButton(Lang.S("查找下一个"), 22, by, 108, true);
            findBtn.Click += delegate { DoFind(); };
            Controls.Add(findBtn);

            if (withReplace)
            {
                var replaceBtn = MakeButton(Lang.S("替换"), 138, by, 86, false);
                replaceBtn.Click += delegate { DoReplaceOne(); };
                Controls.Add(replaceBtn);

                var allBtn = MakeButton(Lang.S("全部替换"), 232, by, 100, false);
                allBtn.Click += delegate { DoReplaceAll(); };
                Controls.Add(allBtn);
            }

            var close = MakeButton(Lang.S("关闭"), 382, by, 64, false);
            close.DialogResult = DialogResult.Cancel;
            Controls.Add(close);
            CancelButton = close;

            _status = new Label
            {
                Text = "",
                ForeColor = Theme.Muted,
                Location = new Point(22, statusY),
                Size = new Size(420, 18),
                Font = UiScale.UiFont(8.5f)
            };
            Controls.Add(_status);

            Shown += delegate { _find.Focus(); _find.SelectAll(); };
        }

        private Label MakeLabel(string text, int y)
        {
            return new Label
            {
                Text = text,
                ForeColor = Theme.Text,
                Location = new Point(22, y),
                Size = new Size(420, 22)
            };
        }

        private TextBox MakeBox(int y)
        {
            return new TextBox
            {
                Location = new Point(22, y),
                Width = 422,
                Font = UiScale.UiFont(10.5f),
                BorderStyle = BorderStyle.FixedSingle
            };
        }

        private Button MakeButton(string text, int x, int y, int w, bool primary)
        {
            return new Button
            {
                Text = text,
                Location = new Point(x, y),
                Size = new Size(w, 30),
                FlatStyle = FlatStyle.System,
                Font = primary ? UiScale.UiFont(9.5f, FontStyle.Bold) : UiScale.UiFont(9.5f)
            };
        }

        private void DoFind()
        {
            string text = _find.Text;
            if (text.Length == 0) { _status.Text = Lang.S("请输入要查找的内容。"); return; }
            if (FindNextHandler == null) return;
            bool found = FindNextHandler(text, _case.Checked);
            _status.Text = found
                ? Lang.S("已找到并选中匹配位置。")
                : Lang.S("未找到匹配内容。");
            if (!found) _find.Focus();
        }

        private void DoReplaceOne()
        {
            if (ReplaceOneHandler == null) return;
            string text = _find.Text;
            if (text.Length == 0) { _status.Text = Lang.S("请输入要查找的内容。"); return; }
            bool replaced = ReplaceOneHandler(text, _replace.Text, _case.Checked);
            if (replaced)
            {
                _status.Text = Lang.S("已替换当前匹配。");
                if (FindNextHandler != null && FindNextHandler(text, _case.Checked))
                    _status.Text = Lang.S("已替换，并选中下一个匹配。");
            }
            else
            {
                DoFind();
            }
        }

        private void DoReplaceAll()
        {
            if (ReplaceAllHandler == null) return;
            string text = _find.Text;
            if (text.Length == 0) { _status.Text = Lang.S("请输入要查找的内容。"); return; }
            int count = ReplaceAllHandler(text, _replace.Text, _case.Checked);
            _status.Text = count > 0 ? Lang.F("已全部替换，共 {0} 处。", count) : Lang.S("未找到匹配内容。");
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Enter && _find.Focused)
            {
                DoFind();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }
}

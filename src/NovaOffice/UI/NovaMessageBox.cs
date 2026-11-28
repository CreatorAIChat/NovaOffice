using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>
    /// NOVA 风格消息框：与设置对话框共用深色标题栏、薄荷主按钮和白色内容区，
    /// 方法签名兼容 MessageBox，便于在业务代码中直接替换。
    /// </summary>
    public static class NovaMessageBox
    {
        private const int TextLeft = 42;
        private const int TextRight = 28;
        private const int TopPad = 24;

        public static DialogResult Show(string text)
        {
            return Show(null, text, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.None);
        }

        public static DialogResult Show(string text, string caption)
        {
            return Show(null, text, caption, MessageBoxButtons.OK, MessageBoxIcon.None);
        }

        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons)
        {
            return Show(null, text, caption, buttons, MessageBoxIcon.None);
        }

        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            return Show(null, text, caption, buttons, icon);
        }

        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            return Show(null, text, caption, buttons, icon, defaultButton);
        }

        public static DialogResult Show(IWin32Window owner, string text)
        {
            return Show(owner, text, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.None);
        }

        public static DialogResult Show(IWin32Window owner, string text, string caption)
        {
            return Show(owner, text, caption, MessageBoxButtons.OK, MessageBoxIcon.None);
        }

        public static DialogResult Show(IWin32Window owner, string text, string caption, MessageBoxButtons buttons)
        {
            return Show(owner, text, caption, buttons, MessageBoxIcon.None);
        }

        public static DialogResult Show(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            return Show(owner, text, caption, buttons, icon, MessageBoxDefaultButton.Button1);
        }

        public static DialogResult Show(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            using (var form = Create(text, caption, buttons, icon, defaultButton))
            {
                return owner == null ? form.ShowDialog() : form.ShowDialog(owner);
            }
        }

        /// <summary>构造消息框但不显示，供视觉探针和自动化验收使用。</summary>
        public static NovaDialogForm Create(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            return Create(text, caption, buttons, icon, MessageBoxDefaultButton.Button1);
        }

        public static NovaDialogForm Create(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            text = text ?? "";
            if (string.IsNullOrEmpty(caption)) caption = AppInfo.Product;
            int bodyW = text.Length > 90 ? 520 : 468;
            int textW = bodyW - TextLeft - TextRight;
            var font = UiScale.UiFont(9.5f);
            var measured = TextRenderer.MeasureText(text, font, new Size(textW, 0),
                TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            int textH = Math.Max(28, measured.Height + 6);
            bool scroll = textH > 360;
            if (scroll) textH = 340;
            int bodyH = Math.Max(118, TopPad + textH + 66);

            var form = new NovaMessageForm(caption, new Size(bodyW, bodyH));
            form.BackColor = Color.White;

            var bar = new Panel
            {
                Location = new Point(22, TopPad + 3),
                Size = new Size(3, 18),
                BackColor = SeverityColor(icon)
            };
            form.Content.Controls.Add(bar);

            Control message;
            if (scroll)
            {
                var box = new TextBox
                {
                    Text = text,
                    Location = new Point(TextLeft, TopPad),
                    Size = new Size(textW, textH),
                    Multiline = true,
                    ReadOnly = true,
                    BorderStyle = BorderStyle.None,
                    BackColor = Color.White,
                    ForeColor = Theme.Text,
                    Font = font,
                    ScrollBars = ScrollBars.Vertical,
                    WordWrap = true,
                    TabStop = false
                };
                message = box;
            }
            else
            {
                var label = new Label
                {
                    Text = text,
                    Location = new Point(TextLeft, TopPad),
                    Size = new Size(textW, textH),
                    ForeColor = Theme.Text,
                    Font = font,
                    BackColor = Color.Transparent,
                    UseMnemonic = false
                };
                message = label;
            }
            form.Content.Controls.Add(message);

            var specs = ButtonSpecs(buttons);
            int gap = 10;
            int total = 0;
            var sizes = new Size[specs.Length];
            for (int i = 0; i < specs.Length; i++)
            {
                int w = Math.Max(88, TextRenderer.MeasureText(specs[i].Text, font).Width + 34);
                sizes[i] = new Size(w, 32);
                total += w;
            }
            total += gap * Math.Max(0, specs.Length - 1);
            int x = bodyW - 26 - total;
            int y = bodyH - 46;
            int defaultIndex;
            if (defaultButton == MessageBoxDefaultButton.Button2) defaultIndex = 1;
            else if (defaultButton == MessageBoxDefaultButton.Button3) defaultIndex = 2;
            else defaultIndex = 0;
            defaultIndex = Math.Max(0, Math.Min(specs.Length - 1, defaultIndex));

            for (int i = 0; i < specs.Length; i++)
            {
                var spec = specs[i];
                var b = spec.Primary ? form.PrimaryButton(spec.Text) : form.SecondaryButton(spec.Text);
                b.Location = new Point(x, y);
                b.Size = sizes[i];
                b.Tag = spec.Result;
                b.Click += delegate(object s, EventArgs e)
                {
                    var btn = (Button)s;
                    form.DialogResult = (DialogResult)btn.Tag;
                    form.Close();
                };
                form.Content.Controls.Add(b);
                if (i == defaultIndex)
                {
                    b.Focus();
                    form.AcceptButton = b;
                }
                if (spec.Result == DialogResult.Cancel) form.CancelButton = b;
                x += sizes[i].Width + gap;
            }

            form.KeyPreview = true;
            form.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode != Keys.Escape) return;
                var cancel = specs.Length > 1 ? specs[specs.Length - 1].Result : DialogResult.Cancel;
                form.DialogResult = cancel;
                form.Close();
            };
            return form;
        }

        private static Color SeverityColor(MessageBoxIcon icon)
        {
            if (icon == MessageBoxIcon.Error) return Theme.Warn;
            if (icon == MessageBoxIcon.Warning) return Theme.Warn;
            if (icon == MessageBoxIcon.Question) return Theme.Blue;
            return Theme.Accent;
        }

        private sealed class Spec
        {
            public string Text;
            public DialogResult Result;
            public bool Primary;
        }

        private static Spec[] ButtonSpecs(MessageBoxButtons buttons)
        {
            switch (buttons)
            {
                case MessageBoxButtons.OKCancel:
                    return new[]
                    {
                        new Spec { Text = Lang.S("取消"), Result = DialogResult.Cancel },
                        new Spec { Text = Lang.S("确定"), Result = DialogResult.OK, Primary = true }
                    };
                case MessageBoxButtons.YesNo:
                    return new[]
                    {
                        new Spec { Text = Lang.S("否"), Result = DialogResult.No },
                        new Spec { Text = Lang.S("是"), Result = DialogResult.Yes, Primary = true }
                    };
                case MessageBoxButtons.YesNoCancel:
                    return new[]
                    {
                        new Spec { Text = Lang.S("取消"), Result = DialogResult.Cancel },
                        new Spec { Text = Lang.S("否"), Result = DialogResult.No },
                        new Spec { Text = Lang.S("是"), Result = DialogResult.Yes, Primary = true }
                    };
                case MessageBoxButtons.AbortRetryIgnore:
                    return new[]
                    {
                        new Spec { Text = Lang.S("中止"), Result = DialogResult.Abort },
                        new Spec { Text = Lang.S("忽略"), Result = DialogResult.Ignore },
                        new Spec { Text = Lang.S("重试"), Result = DialogResult.Retry, Primary = true }
                    };
                case MessageBoxButtons.RetryCancel:
                    return new[]
                    {
                        new Spec { Text = Lang.S("取消"), Result = DialogResult.Cancel },
                        new Spec { Text = Lang.S("重试"), Result = DialogResult.Retry, Primary = true }
                    };
                default:
                    return new[]
                    {
                        new Spec { Text = Lang.S("确定"), Result = DialogResult.OK, Primary = true }
                    };
            }
        }

        private sealed class NovaMessageForm : NovaDialogForm
        {
            public NovaMessageForm(string title, Size bodySize) : base(title, bodySize)
            {
                ShowInTaskbar = false;
                StartPosition = FormStartPosition.CenterParent;
            }
        }
    }
}

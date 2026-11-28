using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>页眉 / 页脚 / 页码设置。页眉页脚会随 DOCX、打印与 PDF 一起保存。</summary>
    public class PageChromeForm : Form
    {
        private readonly TextBox _header;
        private readonly TextBox _footer;
        private readonly CheckBox _pageNumbers;

        private PageChromeForm(string header, string footer, bool pageNumbers)
        {
            Text = "页眉 / 页脚 / 页码";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(540, 356);
            BackColor = Color.FromArgb(248, 250, 252);
            Font = UiScale.UiFont(9.5f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var head = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Theme.Ink };
            Controls.Add(head);
            head.Controls.Add(new Label
            {
                Text = "NOVA  ·  页眉 / 页脚 / 页码",
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                Font = UiScale.UiFont(10.5f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0)
            });

            Controls.Add(LabelAt("页眉（显示在每页顶部）", 20, 60));
            _header = BoxAt(header, 20, 82, 500, 72);
            Controls.Add(_header);

            Controls.Add(LabelAt("页脚（显示在每页底部）", 20, 164));
            _footer = BoxAt(footer, 20, 186, 500, 72);
            Controls.Add(_footer);

            _pageNumbers = new CheckBox
            {
                Text = "在页脚右侧显示页码：第 X / Y 页",
                Checked = pageNumbers,
                Location = new Point(22, 266),
                Size = new Size(400, 24),
                ForeColor = Theme.Text
            };
            Controls.Add(_pageNumbers);

            Controls.Add(new Label
            {
                Text = "提示：可在页眉/页脚中使用 {page}、{pages} 占位符；留空则不写入。",
                ForeColor = Theme.Muted,
                Location = new Point(22, 292),
                Size = new Size(496, 20),
                Font = UiScale.UiFont(8.5f)
            });

            var ok = new Button
            {
                Text = Lang.S("确定"),
                DialogResult = DialogResult.OK,
                Location = new Point(356, 316),
                Size = new Size(76, 30),
                FlatStyle = FlatStyle.System
            };
            var cancel = new Button
            {
                Text = Lang.S("取消"),
                DialogResult = DialogResult.Cancel,
                Location = new Point(440, 316),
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
            return new Label
            {
                Text = text,
                ForeColor = Theme.Text,
                Location = new Point(x, y),
                Size = new Size(500, 20)
            };
        }

        private static TextBox BoxAt(string text, int x, int y, int w, int h)
        {
            return new TextBox
            {
                Text = text ?? "",
                Location = new Point(x, y),
                Size = new Size(w, h),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                AcceptsReturn = true,
                Font = UiScale.UiFont(10f),
                BorderStyle = BorderStyle.FixedSingle
            };
        }

        public static bool Show(IWin32Window owner, string header, string footer, bool pageNumbers,
            out string newHeader, out string newFooter, out bool newPageNumbers)
        {
            using (var f = new PageChromeForm(header, footer, pageNumbers))
            {
                bool ok = f.ShowDialog(owner) == DialogResult.OK;
                newHeader = ok ? f._header.Text : header;
                newFooter = ok ? f._footer.Text : footer;
                newPageNumbers = ok ? f._pageNumbers.Checked : pageNumbers;
                return ok;
            }
        }
    }
}

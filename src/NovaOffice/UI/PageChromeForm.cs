using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>页眉 / 页脚 / 页码设置。页眉页脚会随 DOCX、打印与 PDF 一起保存。</summary>
    public class PageChromeForm : NovaDialogForm
    {
        private readonly TextBox _header;
        private readonly TextBox _footer;
        private readonly CheckBox _pageNumbers;

        private PageChromeForm(string header, string footer, bool pageNumbers)
            : base("页眉 / 页脚 / 页码", new Size(540, 310))
        {
            Text = "页眉 / 页脚 / 页码";
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(LabelAt("页眉（显示在每页顶部）", 20, 14));
            _header = BoxAt(header, 20, 36, 500, 72);
            Body.Controls.Add(_header);

            Body.Controls.Add(LabelAt("页脚（显示在每页底部）", 20, 118));
            _footer = BoxAt(footer, 20, 140, 500, 72);
            Body.Controls.Add(_footer);

            _pageNumbers = new CheckBox
            {
                Text = "在页脚右侧显示页码：第 X / Y 页",
                Checked = pageNumbers,
                Location = new Point(22, 220),
                Size = new Size(400, 24),
                ForeColor = Theme.Text
            };
            Body.Controls.Add(_pageNumbers);

            Body.Controls.Add(new Label
            {
                Text = "提示：可在页眉/页脚中使用 {page}、{pages} 占位符；留空则不写入。",
                ForeColor = Theme.Muted,
                Location = new Point(22, 246),
                Size = new Size(496, 20),
                Font = UiScale.UiFont(8.5f)
            });

            var ok = new Button
            {
                Text = Lang.S("确定"),
                DialogResult = DialogResult.OK,
                Location = new Point(356, 270),
                Size = new Size(76, 30)
            };
            var cancel = new Button
            {
                Text = Lang.S("取消"),
                DialogResult = DialogResult.Cancel,
                Location = new Point(440, 270),
                Size = new Size(76, 30)
            };
            Body.Controls.Add(ok);
            Body.Controls.Add(cancel);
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

using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Doc;

namespace NovaOffice.UI
{
    /// <summary>当前节的页眉页脚、页码与纸张方向。</summary>
    public class DocSectionForm : NovaDialogForm
    {
        private readonly TextBox _header;
        private readonly TextBox _footer;
        private readonly CheckBox _pages;
        private readonly CheckBox _landscape;

        public string HeaderText { get { return _header.Text.Trim(); } }
        public string FooterText { get { return _footer.Text.Trim(); } }
        public bool PageNumbers { get { return _pages.Checked; } }
        public bool Landscape { get { return _landscape.Checked; } }

        public DocSectionForm(int index, int count, DocSection sec)
            : base("分节设置", new Size(480, 330))
        {
            sec = sec ?? new DocSection();
            Text = "分节设置 · 第 " + (index + 1) + " / " + count + " 节";
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label { Text = "页眉", Location = new Point(18, 18), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _header = new TextBox { Location = new Point(84, 14), Size = new Size(370, 24), BorderStyle = BorderStyle.FixedSingle, Text = sec.HeaderText ?? "" };
            Body.Controls.Add(_header);

            Body.Controls.Add(new Label { Text = "页脚", Location = new Point(18, 54), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _footer = new TextBox { Location = new Point(84, 50), Size = new Size(370, 24), BorderStyle = BorderStyle.FixedSingle, Text = sec.FooterText ?? "" };
            Body.Controls.Add(_footer);

            Body.Controls.Add(new Label
            {
                Text = "可用 {page} / {pages} 或 {页码} / {总页数} 占位；每节可独立设置页眉页脚。",
                Location = new Point(18, 82),
                Size = new Size(430, 40),
                ForeColor = Theme.Muted
            });

            _pages = new CheckBox { Text = "显示页码", Location = new Point(84, 126), Size = new Size(120, 24), Checked = sec.PageNumbers };
            _landscape = new CheckBox { Text = "横向纸张（该节）", Location = new Point(220, 126), Size = new Size(160, 24), Checked = sec.Landscape };
            Body.Controls.Add(_pages); Body.Controls.Add(_landscape);

            Body.Controls.Add(new Label
            {
                Text = "分节符会把后续内容放到新页并建立独立节；在文档中移动插入点后再次设置即可编辑其他节。",
                Location = new Point(18, 168),
                Size = new Size(440, 48),
                ForeColor = Theme.Muted
            });

            var ok = new Button { Text = "确定", Location = new Point(270, 280), Size = new Size(88, 32), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(368, 280), Size = new Size(88, 32), DialogResult = DialogResult.Cancel };
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
        }
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>单元格批注编辑器（原生 Excel 批注，保存为 comments + VML）。</summary>
    public class CellCommentForm : NovaDialogForm
    {
        private readonly TextBox _text;
        private readonly TextBox _author;
        public string CommentText { get { return _text.Text; } }
        public string Author { get { return _author.Text; } }

        private CellCommentForm(string cell, string text, string author)
            : base("单元格批注", new Size(440, 270))
        {
            Text = "单元格批注 · " + cell;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);
            Body.Controls.Add(new Label { Text = "批注内容", Location = new Point(18, 14), Size = new Size(200, 18), ForeColor = Theme.Muted });
            _text = new TextBox
            {
                Location = new Point(18, 36),
                Size = new Size(404, 150),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Text = text ?? ""
            };
            Body.Controls.Add(_text);
            Body.Controls.Add(new Label { Text = "作者", Location = new Point(18, 196), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _author = new TextBox { Location = new Point(70, 192), Size = new Size(180, 24), BorderStyle = BorderStyle.FixedSingle, Text = author ?? "NOVA" };
            Body.Controls.Add(_author);
            var ok = new Button { Text = "保存批注", Location = new Point(232, 226), Size = new Size(94, 30), DialogResult = DialogResult.OK };
            var del = new Button { Text = "删除批注", Location = new Point(330, 226), Size = new Size(92, 30), DialogResult = DialogResult.Abort };
            Body.Controls.Add(ok); Body.Controls.Add(del);
            AcceptButton = ok;
        }

        public static DialogResult Show(IWin32Window owner, string cell, string text, string author, out string result, out string authorResult)
        {
            using (var f = new CellCommentForm(cell, text, author))
            {
                var r = f.ShowDialog(owner);
                result = f._text.Text;
                authorResult = f._author.Text;
                return r;
            }
        }
    }
}

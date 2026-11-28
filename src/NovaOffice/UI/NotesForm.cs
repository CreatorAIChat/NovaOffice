using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>幻灯片备注页：当前页备注写入 PPTX notesSlide。</summary>
    public class NotesForm : NovaDialogForm
    {
        private readonly SlideEditor _slide;
        private readonly TextBox _text;
        private readonly Label _page;

        public NotesForm(SlideEditor slide)
            : base("演讲者备注", new Size(560, 352), true, new Size(420, 252))
        {
            _slide = slide;
            Text = "演讲者备注";
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            _page = new Label
            {
                Location = new Point(0, 0),
                Size = new Size(560, 26),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0),
                ForeColor = Theme.Muted,
                Font = UiScale.UiFont(8.5f),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            Body.Controls.Add(_page);

            var bottom = new Panel
            {
                Location = new Point(0, 296),
                Size = new Size(560, 56),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };
            Body.Controls.Add(bottom);
            var ok = new Button
            {
                Text = "保存备注",
                DialogResult = DialogResult.OK,
                Location = new Point(344, 8),
                Size = new Size(96, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            var cancel = new Button
            {
                Text = "取消",
                DialogResult = DialogResult.Cancel,
                Location = new Point(448, 8),
                Size = new Size(96, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            bottom.Controls.Add(ok);
            bottom.Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;

            _text = new TextBox
            {
                Location = new Point(14, 34),
                Size = new Size(532, 252),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(10f),
                Text = slide.CurrentNotes
            };
            Body.Controls.Add(_text);

            _page.Text = "第 " + (slide.Deck.Active + 1) + " / " + slide.Deck.Pages.Count + " 页 · 备注仅放映者可见";
        }

        public static bool Show(IWin32Window owner, SlideEditor slide)
        {
            using (var f = new NotesForm(slide))
            {
                if (f.ShowDialog(owner) != DialogResult.OK) return false;
                slide.SetNotes(f._text.Text);
                return true;
            }
        }
    }
}

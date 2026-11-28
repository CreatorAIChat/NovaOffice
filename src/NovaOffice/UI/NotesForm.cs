using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>幻灯片备注页：当前页备注写入 PPTX notesSlide。</summary>
    public class NotesForm : Form
    {
        private readonly SlideEditor _slide;
        private readonly TextBox _text;
        private readonly Label _page;

        public NotesForm(SlideEditor slide)
        {
            _slide = slide;
            Text = "演讲者备注";
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(560, 400);
            MinimumSize = new Size(420, 300);
            BackColor = Color.FromArgb(248, 250, 252);
            Font = UiScale.UiFont(9.5f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var head = new Panel { Location = new Point(0, 0), Size = new Size(560, 48), BackColor = Theme.Ink, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            Controls.Add(head);
            head.Controls.Add(new Label
            {
                Text = "NOVA  ·  演讲者备注",
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                Font = UiScale.UiFont(10.5f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0)
            });

            _page = new Label
            {
                Location = new Point(0, 48),
                Size = new Size(560, 26),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0),
                ForeColor = Theme.Muted,
                Font = UiScale.UiFont(8.5f)
            };
            Controls.Add(_page);

            var bottom = new Panel
            {
                Location = new Point(0, 344),
                Size = new Size(560, 56),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };
            Controls.Add(bottom);
            var ok = new Button
            {
                Text = "保存备注",
                DialogResult = DialogResult.OK,
                Location = new Point(344, 8),
                Size = new Size(96, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                FlatStyle = FlatStyle.System
            };
            var cancel = new Button
            {
                Text = "取消",
                DialogResult = DialogResult.Cancel,
                Location = new Point(448, 8),
                Size = new Size(96, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                FlatStyle = FlatStyle.System
            };
            bottom.Controls.Add(ok);
            bottom.Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;

            _text = new TextBox
            {
                Location = new Point(14, 82),
                Size = new Size(532, 252),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(10f),
                Text = slide.CurrentNotes
            };
            Controls.Add(_text);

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

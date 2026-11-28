using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Doc;

namespace NovaOffice.UI
{
    /// <summary>Word 批注面板：查看、添加、删除，批注锚定当前选区所在段落。</summary>
    public class CommentsForm : Form
    {
        private readonly DocEditor _doc;
        private readonly ListBox _list;
        private readonly TextBox _input;
        private readonly Label _count;

        public CommentsForm(DocEditor doc)
        {
            _doc = doc;
            Text = "批注";
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(580, 430);
            MinimumSize = new Size(460, 340);
            BackColor = Color.FromArgb(248, 250, 252);
            Font = UiScale.UiFont(9.5f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var head = new Panel { Location = new Point(0, 0), Size = new Size(580, 48), BackColor = Theme.Ink, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            Controls.Add(head);
            head.Controls.Add(new Label
            {
                Text = "NOVA  ·  批注",
                ForeColor = Color.White,
                BackColor = Color.Transparent,
                Font = UiScale.UiFont(10.5f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0)
            });

            _count = new Label
            {
                Location = new Point(0, 48),
                Size = new Size(580, 26),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(16, 0, 0, 0),
                ForeColor = Theme.Muted,
                Font = UiScale.UiFont(8.5f)
            };
            Controls.Add(_count);

            var bottom = new Panel
            {
                Location = new Point(0, 286),
                Size = new Size(580, 144),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };
            Controls.Add(bottom);

            _input = new TextBox
            {
                Location = new Point(14, 6),
                Size = new Size(552, 58),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(9.5f)
            };
            bottom.Controls.Add(_input);

            var row = new Panel { Location = new Point(0, 70), Size = new Size(580, 46), Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right };
            bottom.Controls.Add(row);
            var add = new Button
            {
                Text = "添加批注（锚定选区）",
                Location = new Point(0, 8),
                Size = new Size(168, 30),
                FlatStyle = FlatStyle.System
            };
            add.Click += (s, e) =>
            {
                if (_input.Text.Trim().Length == 0) return;
                _doc.AddComment(_input.Text);
                _input.Clear();
                RefreshList();
            };
            row.Controls.Add(add);

            var del = new Button
            {
                Text = "删除所选",
                Location = new Point(176, 8),
                Size = new Size(96, 30),
                FlatStyle = FlatStyle.System
            };
            del.Click += (s, e) =>
            {
                if (_list.SelectedIndex < 0 || _list.SelectedIndex >= _doc.Comments.Count) return;
                _doc.DeleteComment(_doc.Comments[_list.SelectedIndex]);
                RefreshList();
            };
            row.Controls.Add(del);

            var close = new Button
            {
                Text = "关闭",
                DialogResult = DialogResult.OK,
                Location = new Point(440, 8),
                Size = new Size(96, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                FlatStyle = FlatStyle.System
            };
            row.Controls.Add(close);
            AcceptButton = null;
            CancelButton = close;

            _list = new ListBox
            {
                Location = new Point(14, 78),
                Size = new Size(552, 200),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                BorderStyle = BorderStyle.FixedSingle,
                IntegralHeight = false,
                Font = UiScale.UiFont(9.5f),
                BackColor = Color.White
            };
            _list.DoubleClick += (s, e) =>
            {
                if (_list.SelectedIndex < 0 || _list.SelectedIndex >= _doc.Comments.Count) return;
                var c = _doc.Comments[_list.SelectedIndex];
                MessageBox.Show(this, c.Text, "批注 · 段落 " + (c.P1 + 1) + (c.P2 != c.P1 ? "-" + (c.P2 + 1) : "") + " · " + c.Author,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            };
            Controls.Add(_list);

            RefreshList();
        }

        private void RefreshList()
        {
            _list.Items.Clear();
            foreach (var c in _doc.Comments)
            {
                string anchor = c.P2 == c.P1 ? "段落 " + (c.P1 + 1) : "段落 " + (c.P1 + 1) + "-" + (c.P2 + 1);
                string preview = c.Text.Replace("\r", " ").Replace("\n", " ");
                if (preview.Length > 44) preview = preview.Substring(0, 44) + "…";
                _list.Items.Add(c.Author + " · " + anchor + "  " + preview);
            }
            _count.Text = "共 " + _doc.Comments.Count + " 条批注 · 文档中以浅黄色标记锚定段落";
        }
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>SmartArt 布局、条目与主题色。</summary>
    public class SmartArtForm : NovaDialogForm
    {
        private readonly ComboBox _layout;
        private readonly TextBox _items;
        private readonly Button _color;
        private Color _accent;

        public SmartLayoutKind Layout { get { return (SmartLayoutKind)_layout.SelectedIndex; } }
        public string[] Items
        {
            get
            {
                var arr = (_items.Text ?? "").Replace("\r\n", "\n").Split('\n');
                var list = new System.Collections.Generic.List<string>();
                foreach (var s in arr) if (s.Trim().Length > 0) list.Add(s.Trim());
                return list.ToArray();
            }
        }
        public Color Accent { get { return _accent; } }

        private SmartArtForm(SmartLayoutKind layout, string items, Color accent)
            : base("SmartArt 图形", new Size(500, 380))
        {
            Text = "SmartArt 图形";
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);
            _accent = accent.A == 0 ? Color.FromArgb(0, 208, 156) : accent;

            Body.Controls.Add(new Label { Text = "布局", Location = new Point(18, 18), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _layout = new ComboBox { Location = new Point(84, 14), Size = new Size(180, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _layout.Items.AddRange(new object[] { "列表", "流程", "循环", "层级" });
            _layout.SelectedIndex = (int)layout;
            Body.Controls.Add(_layout);

            Body.Controls.Add(new Label { Text = "主题色", Location = new Point(290, 18), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _color = new Button { Location = new Point(356, 13), Size = new Size(100, 30), BackColor = _accent };
            _color.Click += (s, e) =>
            {
                using (var d = new ColorDialog { Color = _accent, FullOpen = true })
                    if (d.ShowDialog(this) == DialogResult.OK) { _accent = d.Color; _color.BackColor = d.Color; }
            };
            Body.Controls.Add(_color);

            Body.Controls.Add(new Label { Text = "条目（每行一个）", Location = new Point(18, 54), Size = new Size(120, 18), ForeColor = Theme.Muted });
            _items = new TextBox
            {
                Location = new Point(18, 78), Size = new Size(460, 204),
                Multiline = true, ScrollBars = ScrollBars.Vertical, BorderStyle = BorderStyle.FixedSingle,
                Text = (items ?? "").Replace("\n", "\r\n"), Font = UiScale.UiFont(10f)
            };
            Body.Controls.Add(_items);
            Body.Controls.Add(new Label
            {
                Text = "列表：纵向编号；流程：横向步骤；循环：环形；层级：根节点加子节点。图形可整体移动、缩放和设置动画。",
                Location = new Point(18, 288), Size = new Size(460, 38), ForeColor = Theme.Muted
            });

            var ok = new Button { Text = "确定", Location = new Point(290, 334), Size = new Size(84, 30), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(384, 334), Size = new Size(84, 30), DialogResult = DialogResult.Cancel };
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
        }

        public static bool Show(IWin32Window owner, SmartLayoutKind layout, string items, Color accent,
            out SmartLayoutKind outLayout, out string outItems, out Color outAccent)
        {
            using (var f = new SmartArtForm(layout, items, accent))
            {
                if (f.ShowDialog(owner) != DialogResult.OK)
                {
                    outLayout = layout; outItems = items; outAccent = accent;
                    return false;
                }
                outLayout = f.Layout;
                outItems = string.Join("\n", f.Items);
                outAccent = f.Accent;
                return true;
            }
        }
    }
}

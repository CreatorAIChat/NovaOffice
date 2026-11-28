using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    public class FlyoutEntry
    {
        public string Id;
        public string Text;
        public string Hint;
        public bool Toggle;
        public bool Checked;
        public bool Danger;

        public FlyoutEntry(string id, string text, string hint = null)
        {
            Id = id; Text = Lang.S(text); Hint = Lang.S(hint);
        }
    }

    /// <summary>右上角设置浮层，纯 GDI+ 绘制，含开关控件。</summary>
    public class Flyout : Control
    {
        private readonly List<FlyoutEntry> _entries = new List<FlyoutEntry>();
        private int _hover = -1;

        public event Action<string> Choose;

        public Flyout()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            Visible = false;
            SyncScale();
            BackColor = Theme.Paper;
        }

        public int PreferredWidth { get { return UiScale.I(306); } }

        public void SyncScale()
        {
            Width = PreferredWidth;
            Height = UiScale.I(52) + _entries.Count * UiScale.I(50) + UiScale.I(12);
            Invalidate();
        }

        public void SetEntries(List<FlyoutEntry> entries)
        {
            _entries.Clear();
            if (entries != null) _entries.AddRange(entries);
            Height = UiScale.I(52) + _entries.Count * UiScale.I(50) + UiScale.I(12);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackColor);

            var panel = new RectangleF(UiScale.I(8), UiScale.I(4), Width - UiScale.I(16), Height - UiScale.I(14));
            Theme.Shadow(g, panel, UiScale.I(10), 8, 40);
            Theme.FillRound(g, panel, UiScale.I(10), Color.White);
            Theme.DrawRound(g, panel, UiScale.I(10), Theme.Line, 1);

            Theme.UiText(g, "NOVA OFFICE", UiScale.NumFont(8f, FontStyle.Bold), Theme.Muted,
                new Rectangle(UiScale.I(24), UiScale.I(18), UiScale.I(180), UiScale.I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("套件设置"), UiScale.UiFont(11f, FontStyle.Bold), Theme.Text,
                new Rectangle(UiScale.I(24), UiScale.I(34), UiScale.I(200), UiScale.I(22)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            int y = UiScale.I(62);
            for (int i = 0; i < _entries.Count; i++)
            {
                var it = _entries[i];
                var row = new Rectangle(UiScale.I(14), y, Width - UiScale.I(28), UiScale.I(46));
                if (_hover == i)
                    Theme.FillRound(g, row, UiScale.I(7), Color.FromArgb(246, 247, 249));

                Color c = it.Danger ? Theme.Warn : Theme.Text;
                Theme.UiText(g, it.Text, UiScale.UiFont(9.5f), c,
                    new Rectangle(UiScale.I(26), y + UiScale.I(5), UiScale.I(200), UiScale.I(20)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                if (!string.IsNullOrEmpty(it.Hint))
                    Theme.UiText(g, it.Hint, UiScale.UiFont(8f), Theme.Muted,
                        new Rectangle(UiScale.I(26), y + UiScale.I(22), UiScale.I(210), UiScale.I(18)),
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                if (it.Toggle)
                {
                    int sx = Width - UiScale.I(66), sy = y + UiScale.I(13);
                    using (var b = new SolidBrush(it.Checked ? Theme.Accent : Color.FromArgb(220, 224, 229)))
                        g.FillPath(b, Theme.RoundRect(new RectangleF(sx, sy, UiScale.I(36), UiScale.I(20)), UiScale.I(10)));
                    using (var b = new SolidBrush(Color.White))
                        g.FillEllipse(b, it.Checked ? sx + UiScale.I(18) : sx + UiScale.I(2), sy + UiScale.I(2),
                            UiScale.I(16), UiScale.I(16));
                }
                else
                {
                    Icons.Draw(g, "next", new RectangleF(Width - UiScale.I(46), y + UiScale.I(15), UiScale.I(14), UiScale.I(14)), Theme.Muted);
                }
                y += UiScale.I(50);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hover = -1;
            int y = UiScale.I(62);
            for (int i = 0; i < _entries.Count; i++)
            {
                if (e.Y >= y && e.Y < y + UiScale.I(46)) { hover = i; break; }
                y += UiScale.I(50);
            }
            if (hover != _hover) { _hover = hover; Cursor = hover >= 0 ? Cursors.Hand : Cursors.Default; Invalidate(); }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = -1;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            int y = UiScale.I(62);
            for (int i = 0; i < _entries.Count; i++)
            {
                if (e.Y >= y && e.Y < y + UiScale.I(46))
                {
                    if (Choose != null) Choose(_entries[i].Id);
                    return;
                }
                y += UiScale.I(50);
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    public class TabInfo
    {
        public string Title;
        public bool Dirty;
        public EditorKind Kind;
    }

    /// <summary>文档标签栏（自绘），支持切换、关闭与新建；尺寸跟随 UiScale。</summary>
    public class DocTabStrip : Control
    {
        public static int HeightPx { get { return UiScale.I(34); } }

        private readonly List<TabInfo> _tabs = new List<TabInfo>();
        private readonly List<Rectangle> _tabRects = new List<Rectangle>();
        private Rectangle _newRect;
        private int _active = -1;
        private int _hover = -1;
        private int _hoverClose = -1;

        public event Action<int> TabSelected;
        public event Action<int> TabClosed;
        public event Action NewClicked;

        public DocTabStrip()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = HeightPx;
            BackColor = Color.FromArgb(250, 251, 252);
        }

        public int ActiveIndex { get { return _active; } }

        public void SyncScale()
        {
            Height = HeightPx;
            Invalidate();
        }

        public void SetTabs(List<TabInfo> tabs, int active)
        {
            _tabs.Clear();
            if (tabs != null) _tabs.AddRange(tabs);
            _active = active;
            Invalidate();
        }

        public int TabCount { get { return _tabs.Count; } }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackColor);
            _tabRects.Clear();

            using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 0, Height - 1, Width, Height - 1);

            int x = UiScale.I(8);
            for (int i = 0; i < _tabs.Count; i++)
            {
                var info = _tabs[i];
                Font f = i == _active ? UiScale.UiFont(9f, FontStyle.Bold) : UiScale.UiFont(9f);
                int tw = Math.Min(UiScale.I(210), Theme.Measure(g, info.Title, f) + UiScale.I(58));
                var rect = new Rectangle(x, UiScale.I(4), tw, Height - UiScale.I(6));
                _tabRects.Add(rect);

                if (i == _active)
                {
                    Theme.FillRound(g, new RectangleF(rect.X, rect.Y, rect.Width, rect.Height + UiScale.I(2)), UiScale.I(5), Color.White);
                    using (var b = new SolidBrush(Theme.Accent))
                        g.FillRectangle(b, rect.X + UiScale.I(10), Height - UiScale.I(3), rect.Width - UiScale.I(20), UiScale.I(2));
                }
                else if (i == _hover)
                {
                    Theme.FillRound(g, new RectangleF(rect.X, rect.Y, rect.Width, rect.Height), UiScale.I(5), Color.FromArgb(244, 246, 248));
                }

                int icon = UiScale.I(14);
                int iconX = rect.X + UiScale.I(10);
                Icons.Draw(g, info.Kind == EditorKind.Sheet ? "sheet" : (info.Kind == EditorKind.Slide ? "slide" : "doc"),
                    new RectangleF(iconX, rect.Y + (rect.Height - icon) / 2f, icon, icon),
                    i == _active ? Theme.Ink : Theme.Muted);

                int textLeft = iconX + UiScale.I(20);
                int textW = rect.Width - (textLeft - rect.X) - UiScale.I(22);
                Theme.UiText(g, Theme.Ellipsis(g, info.Title, f, textW), f, i == _active ? Theme.Text : Theme.Muted,
                    new Rectangle(textLeft, rect.Y, textW, rect.Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                if (info.Dirty)
                {
                    using (var b = new SolidBrush(Theme.AccentDark))
                        g.FillEllipse(b, rect.Right - UiScale.I(26), rect.Y + rect.Height / 2 - UiScale.I(3), UiScale.I(6), UiScale.I(6));
                }

                int closeS = UiScale.I(16);
                var closeRect = new Rectangle(rect.Right - UiScale.I(20), rect.Y + (rect.Height - closeS) / 2, closeS, closeS);
                if ((i == _hover && _hoverClose == i) || i == _active)
                {
                    if (_hoverClose == i)
                        Theme.FillRound(g, closeRect, UiScale.I(4), Color.FromArgb(235, 238, 242));
                    Icons.Draw(g, "close", closeRect, _hoverClose == i ? Theme.Ink : Theme.Muted);
                }

                x += tw + UiScale.I(2);
            }

            _newRect = new Rectangle(x + UiScale.I(4), UiScale.I(6), UiScale.I(24), Height - UiScale.I(10));
            if (_hover == -2) Theme.FillRound(g, _newRect, UiScale.I(4), Theme.Hover);
            Icons.Draw(g, "plus", new RectangleF(_newRect.X + UiScale.I(4), _newRect.Y + UiScale.I(3), UiScale.I(16), UiScale.I(16)), Theme.Muted);

            if (_tabs.Count == 0)
                Theme.UiText(g, "NOVA OFFICE · 新建或打开文档", UiScale.UiFont(8.5f), Theme.Muted,
                    new Rectangle(UiScale.I(16), 0, Width - UiScale.I(32), Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hover = -1, close = -1;
            for (int i = 0; i < _tabRects.Count; i++)
            {
                if (_tabRects[i].Contains(e.Location))
                {
                    hover = i;
                    int cs = UiScale.I(16);
                    var cr = new Rectangle(_tabRects[i].Right - UiScale.I(20), _tabRects[i].Y + (_tabRects[i].Height - cs) / 2, cs, cs);
                    if (cr.Contains(e.Location)) close = i;
                    break;
                }
            }
            if (e.Location.X >= _newRect.Left - UiScale.I(4) && e.Location.X <= _newRect.Right + UiScale.I(4) &&
                e.Location.Y >= _newRect.Top && e.Location.Y <= _newRect.Bottom) hover = -2;

            if (hover != _hover || close != _hoverClose)
            {
                _hover = hover;
                _hoverClose = close;
                Cursor = (hover != -1) ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = -1;
            _hoverClose = -1;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            for (int i = 0; i < _tabRects.Count; i++)
            {
                if (_tabRects[i].Contains(e.Location))
                {
                    int cs = UiScale.I(16);
                    var cr = new Rectangle(_tabRects[i].Right - UiScale.I(20), _tabRects[i].Y + (_tabRects[i].Height - cs) / 2, cs, cs);
                    if (cr.Contains(e.Location))
                    {
                        if (TabClosed != null) TabClosed(i);
                    }
                    else if (TabSelected != null) TabSelected(i);
                    return;
                }
            }

            if (e.Location.X >= _newRect.Left - UiScale.I(4) && e.Location.X <= _newRect.Right + UiScale.I(4) &&
                e.Location.Y >= _newRect.Top && e.Location.Y <= _newRect.Bottom)
            {
                if (NewClicked != null) NewClicked();
            }
        }
    }
}

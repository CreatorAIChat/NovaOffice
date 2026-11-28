using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    public class RibbonItem
    {
        public string Id;
        public string Label;
        public string Icon;
        public string Group;
        public bool Enabled = true;
        public bool Toggle;
        public bool Checked;

        public RibbonItem(string id, string label, string icon, string group, bool toggle = false)
        {
            Id = id; Label = Lang.S(label); Icon = icon; Group = Lang.S(group); Toggle = toggle;
        }
    }

    internal class ItemHit
    {
        public Rectangle Rect;
        public RibbonItem Item;
    }

    internal class TabHit
    {
        public Rectangle Rect;
        public string Text;
        public int Index;
    }

    /// <summary>手写 GDI+ Ribbon：标签、分组、图标按钮全部自绘；尺寸跟随 UiScale。</summary>
    public class Ribbon : Control
    {
        public static int TabH { get { return UiScale.I(34); } }
        public static int BarH { get { return UiScale.I(66); } }
        // 按钮宽度随缩放增大，但设上限，保证 140%–150% 时整条 Ribbon 仍不横向溢出。
        private static int ItemW { get { return Math.Min(68, UiScale.I(62)); } }

        private List<string> _tabs = new List<string>();
        private List<RibbonItem> _items = new List<RibbonItem>();
        private readonly List<ItemHit> _itemHits = new List<ItemHit>();
        private readonly List<TabHit> _tabHits = new List<TabHit>();
        private int _active = 0;
        private int _hoverItem = -1;
        private int _hoverTab = -1;

        public event Action<string> Command;
        public event Action<int> TabSelected;

        public Ribbon()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = TabH + BarH;
            BackColor = Theme.Panel;
        }

        public int ActiveTab { get { return _active; } }

        public void SyncScale()
        {
            Height = TabH + BarH;
            Invalidate();
        }

        public void SetContent(List<string> tabs, List<RibbonItem> items)
        {
            _tabs = tabs ?? new List<string>();
            _items = items ?? new List<RibbonItem>();
            if (_active >= _tabs.Count) _active = Math.Max(0, _tabs.Count - 1);
            Invalidate();
        }

        public void MarkDirty()
        {
            Invalidate();
        }

        public void SetActiveTab(int index)
        {
            if (index < 0 || index >= _tabs.Count) return;
            _active = index;
            Invalidate();
        }

        public void SetItemEnabled(string id, bool enabled)
        {
            foreach (var it in _items) if (it.Id == id) it.Enabled = enabled;
            Invalidate();
        }

        public void SetItemChecked(string id, bool value)
        {
            foreach (var it in _items) if (it.Id == id) it.Checked = value;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Theme.Panel);
            _itemHits.Clear();
            _tabHits.Clear();

            using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 0, Height - 1, Width, Height - 1);
            using (var pen = new Pen(Color.FromArgb(12, 14, 18), 1))
                g.DrawLine(pen, 0, 0, Width, 0);

            // ---- Tabs ----
            int x = UiScale.I(14);
            for (int i = 0; i < _tabs.Count; i++)
            {
                Font f = i == _active ? UiScale.UiFont(10f, FontStyle.Bold) : UiScale.UiFont(10f);
                int w = Theme.Measure(g, _tabs[i], f) + UiScale.I(26);
                var rect = new Rectangle(x, 0, w, TabH);
                var hit = new TabHit { Rect = rect, Text = _tabs[i], Index = i };
                _tabHits.Add(hit);

                if (i == _hoverTab && i != _active)
                    Theme.FillRound(g, new RectangleF(x + UiScale.I(2), UiScale.I(5), w - UiScale.I(4), TabH - UiScale.I(8)), UiScale.I(6), Color.FromArgb(242, 244, 247));

                Theme.UiText(g, _tabs[i], f, i == _active ? Theme.Text : Theme.Muted, rect, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                if (i == _active)
                {
                    using (var b = new SolidBrush(Theme.Accent))
                        g.FillRectangle(b, x + UiScale.I(10), TabH - UiScale.I(3), w - UiScale.I(20), UiScale.I(2));
                }
                x += w + UiScale.I(2);
            }

            // ---- Items ----
            if (_tabs.Count > 0)
            {
                int ix = UiScale.I(12);
                string lastGroup = null;
                bool firstGroup = true;
                foreach (var it in _items)
                {
                    if (it.Group != lastGroup)
                    {
                        if (!firstGroup)
                        {
                            ix += UiScale.I(9);
                            using (var pen = new Pen(Theme.Line))
                                g.DrawLine(pen, ix, TabH + UiScale.I(10), ix, Height - UiScale.I(12));
                            ix += UiScale.I(10);
                        }
                        lastGroup = it.Group;
                        firstGroup = false;
                    }

                    var rect = new Rectangle(ix, TabH + UiScale.I(3), ItemW, BarH - UiScale.I(8));
                    _itemHits.Add(new ItemHit { Rect = rect, Item = it });

                    bool hot = _hoverItem >= 0 && _hoverItem < _itemHits.Count && _itemHits[_hoverItem].Item == it;
                    bool checkedOn = it.Toggle && it.Checked;
                    if (hot && it.Enabled)
                        Theme.FillRound(g, new RectangleF(rect.X + 1, rect.Y, rect.Width - 2, rect.Height), UiScale.I(6), Theme.Hover);
                    else if (checkedOn)
                        Theme.FillRound(g, new RectangleF(rect.X + 1, rect.Y, rect.Width - 2, rect.Height), UiScale.I(6), Theme.AccentSoft);

                    Color iconColor = !it.Enabled ? Color.FromArgb(90, Theme.Muted) : (checkedOn ? Theme.AccentDark : Theme.Ink);
                    int icon = UiScale.I(22);
                    var iconRect = new RectangleF(rect.X + (rect.Width - icon) / 2f, rect.Y + UiScale.I(7), icon, icon);
                    Icons.Draw(g, it.Icon, iconRect, iconColor);

                    Color textColor = !it.Enabled ? Color.FromArgb(120, Theme.Muted) : (checkedOn ? Theme.AccentDark : Theme.Text);
                    Theme.UiText(g, it.Label, UiScale.UiFont(8.5f), textColor,
                        new Rectangle(rect.X, rect.Y + UiScale.I(32), rect.Width, UiScale.I(24)),
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.EndEllipsis);

                    ix += ItemW;
                }
            }

            int mark = Width - UiScale.I(26);
            using (var b = new SolidBrush(Theme.Ink))
                g.FillRectangle(b, mark, TabH - UiScale.I(18), UiScale.I(12), UiScale.I(2));
            Theme.UiText(g, "NOVA", UiScale.NumFont(8f, FontStyle.Bold), Theme.Muted,
                new Rectangle(Width - UiScale.I(76), TabH - UiScale.I(26), UiScale.I(50), UiScale.I(16)),
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hi = -1;
            for (int i = 0; i < _itemHits.Count; i++)
                if (_itemHits[i].Rect.Contains(e.Location)) { hi = i; break; }

            int ht = -1;
            for (int i = 0; i < _tabHits.Count; i++)
                if (_tabHits[i].Rect.Contains(e.Location)) { ht = i; break; }

            if (hi != _hoverItem || ht != _hoverTab)
            {
                _hoverItem = hi;
                _hoverTab = ht;
                Cursor = (hi >= 0 || ht >= 0) ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverItem = -1;
            _hoverTab = -1;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            for (int i = 0; i < _tabHits.Count; i++)
            {
                if (_tabHits[i].Rect.Contains(e.Location))
                {
                    if (_active != i)
                    {
                        _active = i;
                        Invalidate();
                        if (TabSelected != null) TabSelected(i);
                    }
                    return;
                }
            }

            for (int i = 0; i < _itemHits.Count; i++)
            {
                if (_itemHits[i].Rect.Contains(e.Location))
                {
                    var it = _itemHits[i].Item;
                    if (!it.Enabled) return;
                    if (it.Toggle) it.Checked = !it.Checked;
                    Invalidate();
                    if (Command != null) Command(it.Id);
                    return;
                }
            }
        }
    }
}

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
        private static int CompactH { get { return UiScale.I(42); } }
        // 按钮宽度随缩放增大，但设上限，保证 140%–150% 时整条 Ribbon 仍不横向溢出。
        private static int ItemW
        {
            get
            {
                // 100% 下收紧单行按钮，减少两字标签占用过宽；125%/150% 保持原宽度以容纳四字标签。
                if (UiScale.Factor <= 1.001f) return Math.Min(52, UiScale.I(52));
                return Math.Min(70, UiScale.I(62));
            }
        }
        private static Font MeasureFont()
        {
            return UiScale.UiFont(Math.Min(8.5f, 11.0f / UiScale.Factor));
        }
        private Font LabelFont()
        {
            float cap = _rows > 1 ? 9.8f : 11.0f;
            return UiScale.UiFont(Math.Min(8.5f, cap / UiScale.Factor));
        }

        private List<string> _tabs = new List<string>();
        private List<RibbonItem> _items = new List<RibbonItem>();
        private readonly List<ItemHit> _itemHits = new List<ItemHit>();
        private readonly List<TabHit> _tabHits = new List<TabHit>();
        private int _active = 0;
        private int _rows = 1;
        private int _hoverItem = -1;
        private int _hoverTab = -1;

        public int Rows { get { return _rows; } }

        public event Action<string> Command;
        public event Action<int> TabSelected;

        public Ribbon()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = TabH + (_rows == 1 ? BarH : CompactH * _rows);
            BackColor = Theme.Panel;
        }

        public int ActiveTab { get { return _active; } }

        public void SyncScale()
        {
            Height = TabH + (_rows == 1 ? BarH : CompactH * _rows);
            Invalidate();
        }

        public void SetContent(List<string> tabs, List<RibbonItem> items)
        {
            _tabs = tabs ?? new List<string>();
            _items = items ?? new List<RibbonItem>();
            if (_active >= _tabs.Count) _active = Math.Max(0, _tabs.Count - 1);

            // 密集标签页改为双行排布，避免按钮越出右边界或四字标签被挤压。
            _rows = 1;
            int width = Width > 200 ? Width : 0;
            if (width > 0 && _items.Count > 0)
            {
                int maxLabel = 0;
                foreach (var it in _items)
                    maxLabel = Math.Max(maxLabel, TextRenderer.MeasureText(it.Label, MeasureFont()).Width);
                int minSlot = Math.Max(UiScale.I(30), maxLabel + 2);
                int groups = 0;
                string last = null;
                foreach (var it in _items)
                    if (it.Group != last) { groups++; last = it.Group; }
                int need = UiScale.I(12) + _items.Count * minSlot + Math.Max(0, groups - 1) * (UiScale.I(19));
                if (need > width) _rows = 2;
            }

            Height = TabH + (_rows == 1 ? BarH : CompactH * _rows);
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
            if (_tabs.Count > 0 && _items.Count > 0)
            {
                int rows = _rows < 1 ? 1 : _rows;
                int perRow = (_items.Count + rows - 1) / rows;
                int startX = UiScale.I(12);
                Font labelFont = LabelFont();
                bool compact = rows > 1;
                int rowH = compact ? CompactH : BarH;

                for (int row = 0; row < rows; row++)
                {
                    int from = row * perRow;
                    int to = Math.Min(_items.Count, from + perRow);
                    int count = to - from;
                    if (count <= 0) continue;

                    int gapCost = 0;
                    string lastGroup = null;
                    if (!compact)
                        for (int i = from; i < to; i++)
                        {
                            if (_items[i].Group != lastGroup) { gapCost += UiScale.I(9) + UiScale.I(10); lastGroup = _items[i].Group; }
                        }
                    int available = Width - startX - gapCost - UiScale.I(12);
                    int maxSlot = compact ? UiScale.I(96) : ItemW;
                    int baseW = Math.Max(UiScale.I(30), Math.Min(maxSlot, available / count));
                    int[] widths = new int[count];
                    for (int i = 0; i < count; i++) widths[i] = baseW;
                    int remaining = Math.Max(0, available - baseW * count);
                    for (int i = 0; i < count; i++)
                    {
                        int measured = TextRenderer.MeasureText(_items[from + i].Label, labelFont).Width;
                        int needed = compact ? UiScale.I(14) + UiScale.I(4) + measured + UiScale.I(6) : measured + UiScale.I(8);
                        int desired = Math.Min(compact ? UiScale.I(112) : UiScale.I(112), Math.Max(baseW, needed));
                        if (desired > baseW && remaining > 0)
                        {
                            int add = Math.Min(desired - baseW, remaining);
                            widths[i] = baseW + add;
                            remaining -= add;
                        }
                    }

                    int ix = startX;
                    string prevGroup = null;
                    bool firstGroup = true;
                    for (int i = 0; i < count; i++)
                    {
                        var it = _items[from + i];
                        if (!compact && it.Group != prevGroup)
                        {
                            if (!firstGroup)
                            {
                                ix += UiScale.I(9);
                                using (var pen = new Pen(Theme.Line))
                                    g.DrawLine(pen, ix, TabH + row * rowH + UiScale.I(10), ix, TabH + row * rowH + rowH - UiScale.I(8));
                                ix += UiScale.I(10);
                            }
                            prevGroup = it.Group;
                            firstGroup = false;
                        }

                        int iw = widths[i];
                        var rect = new Rectangle(ix, TabH + row * rowH + UiScale.I(3), iw, rowH - UiScale.I(8));
                        _itemHits.Add(new ItemHit { Rect = rect, Item = it });

                        bool hot = _hoverItem >= 0 && _hoverItem < _itemHits.Count && _itemHits[_hoverItem].Item == it;
                        bool checkedOn = it.Toggle && it.Checked;
                        if (hot && it.Enabled)
                            Theme.FillRound(g, new RectangleF(rect.X + 1, rect.Y, rect.Width - 2, rect.Height), UiScale.I(6), Theme.Hover);
                        else if (checkedOn)
                            Theme.FillRound(g, new RectangleF(rect.X + 1, rect.Y, rect.Width - 2, rect.Height), UiScale.I(6), Theme.AccentSoft);

                        Color iconColor = !it.Enabled ? Color.FromArgb(90, Theme.Muted) : (checkedOn ? Theme.AccentDark : Theme.Ink);
                        Color textColor = !it.Enabled ? Color.FromArgb(120, Theme.Muted) : (checkedOn ? Theme.AccentDark : Theme.Text);

                        if (compact)
                        {
                            int icon = UiScale.I(14);
                            int labelW = TextRenderer.MeasureText(it.Label, labelFont).Width;
                            int total = icon + UiScale.I(4) + labelW;
                            int left = rect.X + Math.Max(UiScale.I(3), (rect.Width - total) / 2);
                            Icons.Draw(g, it.Icon, new RectangleF(left, rect.Y + (rect.Height - icon) / 2f, icon, icon), iconColor);
                            Theme.UiText(g, it.Label, labelFont, textColor,
                                new Rectangle(left + icon + UiScale.I(4), rect.Y, Math.Min(labelW + 1, rect.Right - left - icon - UiScale.I(4)), rect.Height),
                                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                        }
                        else
                        {
                            int icon = UiScale.I(22);
                            var iconRect = new RectangleF(rect.X + (rect.Width - icon) / 2f, rect.Y + UiScale.I(7), icon, icon);
                            Icons.Draw(g, it.Icon, iconRect, iconColor);
                            Theme.UiText(g, it.Label, labelFont, textColor,
                                new Rectangle(rect.X, rect.Y + UiScale.I(32), rect.Width, UiScale.I(24)),
                                TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.EndEllipsis);
                        }

                        ix += iw;
                    }
                }
            }

            bool brandFits = _rows == 1 && (_itemHits.Count == 0 || _itemHits[_itemHits.Count - 1].Rect.Right <= Width - UiScale.I(96));
            if (brandFits)
            {
                int mark = Width - UiScale.I(26);
                using (var b = new SolidBrush(Theme.Ink))
                    g.FillRectangle(b, mark, TabH - UiScale.I(18), UiScale.I(12), UiScale.I(2));
                Theme.UiText(g, "NOVA", UiScale.NumFont(8f, FontStyle.Bold), Theme.Muted,
                    new Rectangle(Width - UiScale.I(76), TabH - UiScale.I(26), UiScale.I(50), UiScale.I(16)),
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            }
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





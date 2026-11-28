using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>
    /// 只读的 GDI+ 许可证正文视图：保留原始换行、支持滚轮 / 方向键 / 自定义滚动条。
    /// 不使用原生 TextBox，避免在高 DPI 与离屏渲染时丢失换行。
    /// </summary>
    public class LicenseView : Control
    {
        private string _content = "";
        private int _scroll;

        public LicenseView()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            ForeColor = Theme.Text;
            TabStop = true;
        }

        public string Content
        {
            get { return _content; }
            set { _content = (value ?? "").Replace("\r\n", "\n").Replace('\r', '\n'); _scroll = 0; Invalidate(); }
        }

        private int LineHeight()
        {
            return Math.Max(14, TextRenderer.MeasureText("Ag", Font).Height + 2);
        }

        private int TotalHeight()
        {
            int lines = _content.Length == 0 ? 1 : _content.Split('\n').Length;
            return lines * LineHeight() + 16;
        }

        private int MaxScroll()
        {
            return Math.Max(0, TotalHeight() - ClientSize.Height);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Color.White);
            if (_content.Length == 0) return;

            int lh = LineHeight();
            int y = 8 - _scroll;
            string[] lines = _content.Split('\n');
            var clip = new Rectangle(0, 0, Math.Max(0, ClientSize.Width - 10), ClientSize.Height);
            foreach (string line in lines)
            {
                if (y + lh >= 0 && y <= ClientSize.Height)
                    TextRenderer.DrawText(g, line, Font, new Point(8, y), ForeColor,
                        TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
                y += lh;
            }

            if (TotalHeight() > ClientSize.Height)
            {
                int trackTop = 4, trackH = ClientSize.Height - 8;
                int thumbH = Math.Max(28, (int)(trackH * (double)ClientSize.Height / TotalHeight()));
                int thumbY = trackTop + (int)((trackH - thumbH) * (double)_scroll / Math.Max(1, MaxScroll()));
                using (var b = new SolidBrush(Color.FromArgb(232, 235, 240)))
                    g.FillRectangle(b, ClientSize.Width - 8, trackTop, 4, trackH);
                using (var b = new SolidBrush(Color.FromArgb(176, 184, 196)))
                    g.FillRectangle(b, ClientSize.Width - 9, thumbY, 6, thumbH);
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            ScrollBy(-e.Delta / 3);
            base.OnMouseWheel(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            base.OnMouseDown(e);
        }

        private void ScrollBy(int delta)
        {
            int next = Math.Max(0, Math.Min(MaxScroll(), _scroll + delta));
            if (next != _scroll) { _scroll = next; Invalidate(); }
        }

        protected override bool IsInputKey(Keys keyData)
        {
            if (keyData == Keys.Up || keyData == Keys.Down ||
                keyData == Keys.PageUp || keyData == Keys.PageDown ||
                keyData == Keys.Home || keyData == Keys.End) return true;
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            int page = Math.Max(20, ClientSize.Height - LineHeight());
            if (e.KeyCode == Keys.Up) ScrollBy(-LineHeight());
            else if (e.KeyCode == Keys.Down) ScrollBy(LineHeight());
            else if (e.KeyCode == Keys.PageUp) ScrollBy(-page);
            else if (e.KeyCode == Keys.PageDown) ScrollBy(page);
            else if (e.KeyCode == Keys.Home) ScrollBy(-MaxScroll());
            else if (e.KeyCode == Keys.End) ScrollBy(MaxScroll());
            base.OnKeyDown(e);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            int max = MaxScroll();
            if (_scroll > max) _scroll = max;
            Invalidate();
        }
    }
}

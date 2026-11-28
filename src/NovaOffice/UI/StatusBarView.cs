using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>自绘状态栏：左侧编辑状态，右侧产品标识；随界面缩放同步。</summary>
    public class StatusBarView : Control
    {
        public string Info = Lang.S("就绪");
        public string RightText = AppInfo.Product + "  ·  " + Lang.S("GDI+ 全自绘 UI") + "  ·  v" + AppInfo.Version;

        public StatusBarView()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Panel;
            Height = UiScale.I(28);
        }

        public void SyncScale()
        {
            Height = UiScale.I(28);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(BackColor);
            using (var p = new Pen(Theme.Line)) g.DrawLine(p, 0, 0, Width, 0);

            using (var b = new SolidBrush(Theme.Accent))
                g.FillEllipse(b, UiScale.I(12), Height / 2 - UiScale.I(3), UiScale.I(6), UiScale.I(6));

            Theme.UiText(g, Theme.Ellipsis(g, Info, UiScale.UiFont(8.5f), Width - UiScale.I(360)), UiScale.UiFont(8.5f), Theme.Text,
                new Rectangle(UiScale.I(26), 0, Width - UiScale.I(340), Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            Theme.UiText(g, RightText, UiScale.NumFont(8f), Theme.Muted,
                new Rectangle(Width - UiScale.I(330), 0, UiScale.I(316), Height), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
        }
    }
}

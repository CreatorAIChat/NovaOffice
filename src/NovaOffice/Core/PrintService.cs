using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Windows.Forms;

namespace NovaOffice.Core
{
    /// <summary>打印预览：页面先渲染成位图，再按打印机可打印区域等比缩放。</summary>
    public static class PrintService
    {
        public static void Preview(IWin32Window owner, IList<Bitmap> pages, string title, bool landscape)
        {
            if (pages == null || pages.Count == 0) return;
            using (var doc = new PrintDocument())
            {
                doc.DocumentName = title ?? "NOVA OFFICE";
                doc.DefaultPageSettings.Landscape = landscape;
                int index = 0;
                doc.PrintPage += delegate(object sender, PrintPageEventArgs e)
                {
                    if (index >= pages.Count) { e.HasMorePages = false; return; }
                    var bmp = pages[index];
                    var area = e.MarginBounds;
                    float scale = Math.Min(area.Width / (float)bmp.Width, area.Height / (float)bmp.Height);
                    int w = Math.Max(1, (int)(bmp.Width * scale));
                    int h = Math.Max(1, (int)(bmp.Height * scale));
                    int x = area.X + (area.Width - w) / 2;
                    int y = area.Y + (area.Height - h) / 2;
                    e.Graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    e.Graphics.DrawImage(bmp, new Rectangle(x, y, w, h));
                    index++;
                    e.HasMorePages = index < pages.Count;
                };

                using (var dlg = new PrintPreviewDialog())
                {
                    dlg.Document = doc;
                    dlg.UseAntiAlias = true;
                    dlg.Text = (title ?? "NOVA OFFICE") + " · " + Lang.S("打印预览");
                    dlg.WindowState = FormWindowState.Maximized;
                    dlg.ShowDialog(owner);
                }
            }
        }
    }
}

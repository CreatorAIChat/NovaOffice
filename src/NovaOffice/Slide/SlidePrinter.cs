using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace NovaOffice.Slide
{
    /// <summary>演示文稿打印/PDF 渲染：每页按 16:9 画布输出。</summary>
    public static class SlidePrinter
    {
        public static List<Bitmap> RenderPages(Deck deck, float scale)
        {
            if (deck == null) return new List<Bitmap>();
            scale = Math.Max(1f, Math.Min(3f, scale));
            var pages = new List<Bitmap>();
            for (int i = 0; i < deck.Pages.Count; i++)
            {
                var bmp = new Bitmap((int)Math.Ceiling(Deck.SlideW * scale), (int)Math.Ceiling(Deck.SlideH * scale));
                using (var g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                    g.ScaleTransform(scale, scale);
                    try { SlideRender.PaintSlide(g, deck.Pages[i], new RectangleF(0, 0, Deck.SlideW, Deck.SlideH)); }
                    catch { g.Clear(Color.White); }
                }
                pages.Add(bmp);
            }
            return pages;
        }
    }
}

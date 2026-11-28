using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.CompilerServices;
using NovaOffice.Core;

namespace NovaOffice.Slide
{
    /// <summary>幻灯片对象绘制（画布、缩略图、放映共用）。</summary>
    public static class SlideRender
    {
        private static readonly ConditionalWeakTable<byte[], Image> _imageCache = new ConditionalWeakTable<byte[], Image>();
        private static readonly ConditionalWeakTable<byte[], Dictionary<string, Image>> _effectCache =
            new ConditionalWeakTable<byte[], Dictionary<string, Image>>();

        /// <summary>按图片字节数组缓存解码结果，拖动/缩放时不再逐帧解码 PNG/JPG。</summary>
        public static Image GetCachedImage(byte[] data)
        {
            if (data == null || data.Length == 0) return null;
            return _imageCache.GetValue(data, DecodeImage);
        }

        /// <summary>按字节数组 + 效果参数缓存像素效果图，滑动参数时也不会逐帧重新调色。</summary>
        private static Image GetEffectImage(byte[] data, ShEle e)
        {
            var baseImg = GetCachedImage(data);
            if (baseImg == null) return null;
            string key = e.Brightness + "|" + e.Contrast + "|" + e.Transparency + "|" + (e.Grayscale ? 1 : 0);
            var map = _effectCache.GetValue(data, delegate(byte[] d) { return new Dictionary<string, Image>(); });
            var hit = map.ContainsKey(key) ? map[key] : null;
            if (hit != null) return hit;
            var made = ImageEffects.Apply(baseImg, e.Brightness, e.Contrast, e.Transparency, e.Grayscale);
            if (made == baseImg) return baseImg;
            if (map.Count >= 6)
            {
                foreach (var v in map.Values) if (!ReferenceEquals(v, baseImg)) v.Dispose();
                map.Clear();
            }
            map[key] = made;
            return made;
        }

        private static Image DecodeImage(byte[] data)
        {
            using (var ms = new System.IO.MemoryStream(data))
            using (var src = Image.FromStream(ms, true, true))
                return new Bitmap(src);
        }

        public static void PaintSlide(Graphics g, SlidePage page, RectangleF target)
        {
            PaintSlide(g, page, target, null, -1, 1f, AnimEffect.None);
        }

        /// <summary>放映用：隐藏未播放的动画对象，并对正在播放的对象施加淡入/飞入/缩放。</summary>
        public static void PaintSlide(Graphics g, SlidePage page, RectangleF target, HashSet<int> revealed,
            int activeElement, float t, AnimEffect effect)
        {
            float scale = target.Width / Deck.SlideW;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;

            using (var b = new SolidBrush(page.Bg)) g.FillRectangle(b, target);

            var animated = new HashSet<int>();
            if (revealed != null)
                foreach (var a in page.Animations)
                    if (a.Effect != AnimEffect.None) animated.Add(a.Element);

            for (int i = 0; i < page.Elements.Count; i++)
            {
                var e = page.Elements[i];
                if (revealed != null && animated.Contains(i) && !revealed.Contains(i) && i != activeElement) continue;

                if (i == activeElement && effect != AnimEffect.None && t < 0.999f)
                {
                    PaintAnimated(g, page, e, target, scale, t, effect);
                    continue;
                }
                if (revealed != null && animated.Contains(i) && !revealed.Contains(i) && effect == AnimEffect.None) continue;
                PaintShape(g, e, target.X, target.Y, scale);
            }
        }

        private static void PaintAnimated(Graphics g, SlidePage page, ShEle e, RectangleF target, float scale, float t, AnimEffect effect)
        {
            t = Math.Max(0f, Math.Min(1f, t));
            if (effect == AnimEffect.Fade)
            {
                int w = Math.Max(1, (int)Math.Ceiling(target.Width));
                int h = Math.Max(1, (int)Math.Ceiling(target.Height));
                using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppPArgb))
                {
                    using (var tg = Graphics.FromImage(bmp))
                    {
                        tg.SmoothingMode = SmoothingMode.AntiAlias;
                        tg.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                        PaintShape(tg, e, 0, 0, scale);
                    }
                    using (var attrs = new ImageAttributes())
                    {
                        var cm = new ColorMatrix { Matrix33 = t };
                        attrs.SetColorMatrix(cm, ColorMatrixFlag.Default, ColorAdjustType.Bitmap);
                        g.DrawImage(bmp, Rectangle.Round(target), 0, 0, w, h, GraphicsUnit.Pixel, attrs);
                    }
                }
                return;
            }
            if (effect == AnimEffect.FlyLeft)
            {
                PaintShape(g, e, target.X - (1f - t) * target.Width * 0.45f, target.Y, scale);
                return;
            }
            if (effect == AnimEffect.FlyUp)
            {
                PaintShape(g, e, target.X, target.Y + (1f - t) * target.Height * 0.45f, scale);
                return;
            }
            if (effect == AnimEffect.Zoom)
            {
                float k = 0.55f + 0.45f * t;
                float cx = target.X + (e.X + e.W / 2f) * scale;
                float cy = target.Y + (e.Y + e.H / 2f) * scale;
                var st = g.Save();
                try
                {
                    g.TranslateTransform(cx, cy);
                    g.ScaleTransform(k, k);
                    g.TranslateTransform(-cx, -cy);
                    PaintShape(g, e, target.X, target.Y, scale);
                }
                finally { g.Restore(st); }
                return;
            }
            PaintShape(g, e, target.X, target.Y, scale);
        }

        public static void PaintShape(Graphics g, ShEle e, float ox, float oy, float scale)
        {
            var r = new RectangleF(ox + e.X * scale, oy + e.Y * scale, Math.Max(1, e.W * scale), Math.Max(1, e.H * scale));

            switch (e.Kind)
            {
                case ShKind.Rect:
                    if (e.Fill.A > 0)
                        using (var b = new SolidBrush(e.Fill)) g.FillRectangle(b, r);
                    if (e.Line.A > 0)
                        using (var p = new Pen(e.Line, Math.Max(1f, 1.4f * scale))) g.DrawRectangle(p, r.X, r.Y, r.Width, r.Height);
                    break;
                case ShKind.Ellipse:
                    if (e.Fill.A > 0)
                        using (var b = new SolidBrush(e.Fill)) g.FillEllipse(b, r);
                    if (e.Line.A > 0)
                        using (var p = new Pen(e.Line, Math.Max(1f, 1.4f * scale))) g.DrawEllipse(p, r);
                    break;
                case ShKind.Line:
                    using (var p = new Pen(e.Line.A > 0 ? e.Line : Theme.Ink, Math.Max(1f, 2.5f * scale)))
                        g.DrawLine(p, r.X, r.Y, r.Right, r.Bottom);
                    break;
                case ShKind.Chart:
                    PaintChart(g, e, r);
                    break;
                case ShKind.SmartArt:
                    PaintSmartArt(g, e, r);
                    break;
                case ShKind.Table:
                    PaintTable(g, e, r);
                    break;
                case ShKind.Image:
                    if (e.ImageData != null && e.ImageData.Length > 0)
                    {
                        try
                        {
                            var img = ImageEffects.HasPixelEffects(e.Brightness, e.Contrast, e.Transparency, e.Grayscale)
                                ? GetEffectImage(e.ImageData, e) : GetCachedImage(e.ImageData);
                            if (img != null)
                            {
                                if (e.Shadow)
                                {
                                    float so = Math.Max(2f, 7f * scale);
                                    using (var sb = new SolidBrush(Color.FromArgb(46, 8, 12, 18)))
                                        g.FillRectangle(sb, r.X + so, r.Y + so, r.Width, r.Height);
                                }
                                float cl = CropVal(e.CropLeft), ct = CropVal(e.CropTop);
                                float cr = CropVal(e.CropRight), cb = CropVal(e.CropBottom);
                                if (cl + cr > 0.96f) { float k = 0.96f / (cl + cr); cl *= k; cr *= k; }
                                if (ct + cb > 0.96f) { float k = 0.96f / (ct + cb); ct *= k; cb *= k; }
                                float sx = img.Width * cl, sy = img.Height * ct;
                                float sw = Math.Max(1f, img.Width * (1f - cl - cr));
                                float sh = Math.Max(1f, img.Height * (1f - ct - cb));
                                var state = g.Save();
                                if (e.FlipH || e.FlipV)
                                {
                                    float cx = r.X + r.Width / 2f, cy = r.Y + r.Height / 2f;
                                    g.TranslateTransform(cx, cy);
                                    g.ScaleTransform(e.FlipH ? -1f : 1f, e.FlipV ? -1f : 1f);
                                    g.TranslateTransform(-cx, -cy);
                                }
                                g.DrawImage(img, Rectangle.Round(r), sx, sy, sw, sh, GraphicsUnit.Pixel);
                                g.Restore(state);
                                if (e.BorderWidth > 0)
                                {
                                    float bw = Math.Max(1f, e.BorderWidth * scale * 0.75f);
                                    var bc = e.BorderColor.A == 0 ? Color.White : e.BorderColor;
                                    using (var pen = new Pen(bc, bw))
                                    {
                                        pen.Alignment = PenAlignment.Inset;
                                        g.DrawRectangle(pen, r.X, r.Y, Math.Max(1, r.Width - 1), Math.Max(1, r.Height - 1));
                                    }
                                }
                            }
                        }
                        catch
                        {
                            using (var b = new SolidBrush(Color.FromArgb(238, 241, 245))) g.FillRectangle(b, r);
                        }
                    }
                    else
                    {
                        using (var b = new SolidBrush(Color.FromArgb(238, 241, 245))) g.FillRectangle(b, r);
                        using (var p = new Pen(Theme.Line2)) g.DrawRectangle(p, r.X, r.Y, r.Width, r.Height);
                    }
                    break;
            }

            if (e.Kind == ShKind.Image || e.Kind == ShKind.Table) return;

            if (string.IsNullOrEmpty(e.Text) && e.Kind == ShKind.Text) return;
            if (string.IsNullOrEmpty(e.Text)) return;

            float pt = e.FontSize * 0.75f * scale;
            pt = Math.Max(4f, Math.Min(400f, pt));
            pt = (float)Math.Round(pt * 2) / 2f;
            var style = FontStyle.Regular;
            if (e.Bold) style |= FontStyle.Bold;
            if (e.Italic) style |= FontStyle.Italic;

            var fmt = new StringFormat(StringFormatFlags.NoClip);
            fmt.Alignment = e.Align == ShAlign.Center ? StringAlignment.Center : (e.Align == ShAlign.Right ? StringAlignment.Far : StringAlignment.Near);
            fmt.LineAlignment = e.Kind == ShKind.Text ? StringAlignment.Near : StringAlignment.Center;
            fmt.Trimming = StringTrimming.None;

            var pad = 8f * scale;
            var tr = new RectangleF(r.X + pad, r.Y + pad, Math.Max(4, r.Width - pad * 2), Math.Max(4, r.Height - pad * 2));
            using (var b = new SolidBrush(e.Color))
                g.DrawString(e.Text, Theme.F(pt, style), b, tr, fmt);
        }

        private static void PaintTable(Graphics g, ShEle e, RectangleF r)
        {
            e.EnsureTable();
            float[] cw = new float[e.TableCols];
            float[] rh = new float[e.TableRows];
            float totalW = 0, totalH = 0;
            for (int c = 0; c < e.TableCols; c++) { cw[c] = Math.Max(1, e.TableColWidths[c]); totalW += cw[c]; }
            for (int i = 0; i < e.TableRows; i++) { rh[i] = Math.Max(1, e.TableRowHeights[i]); totalH += rh[i]; }
            if (totalW <= 0) totalW = 1;
            if (totalH <= 0) totalH = 1;

            float[] xs = new float[e.TableCols + 1];
            float[] ys = new float[e.TableRows + 1];
            xs[0] = r.X; ys[0] = r.Y;
            for (int c = 0; c < e.TableCols; c++) xs[c + 1] = xs[c] + cw[c] / totalW * r.Width;
            for (int i = 0; i < e.TableRows; i++) ys[i + 1] = ys[i] + rh[i] / totalH * r.Height;

            using (var border = new Pen(Color.FromArgb(186, 194, 204)))
            {
                for (int i = 0; i < e.TableRows; i++)
                {
                    for (int c = 0; c < e.TableCols; c++)
                    {
                        var cell = new RectangleF(xs[c], ys[i], xs[c + 1] - xs[c], ys[i + 1] - ys[i]);
                        Color bg = i == 0 ? e.TableHeaderFill : Color.White;
                        using (var b = new SolidBrush(bg)) g.FillRectangle(b, cell);
                        string text = e.TableCell(i, c);
                        if (text.Length > 0)
                        {
                            float fs = Math.Max(5f, Math.Min(e.FontSize * 0.52f, (ys[i + 1] - ys[i]) * 0.62f));
                            var fmt = new StringFormat(StringFormatFlags.NoClip)
                            {
                                Alignment = StringAlignment.Center,
                                LineAlignment = StringAlignment.Center,
                                Trimming = StringTrimming.EllipsisCharacter
                            };
                            using (var b = new SolidBrush(e.Color))
                                g.DrawString(text, Theme.F(fs, i == 0 ? FontStyle.Bold : FontStyle.Regular),
                                    b, new RectangleF(cell.X + 3, cell.Y + 1, Math.Max(2, cell.Width - 6), Math.Max(2, cell.Height - 2)), fmt);
                        }
                        g.DrawRectangle(border, cell.X, cell.Y, cell.Width, cell.Height);
                    }
                }
            }
        }

        private static void PaintSmartArt(Graphics g, ShEle e, RectangleF r)
        {
            var items = e.SmartItems;
            if (items == null || items.Count == 0)
            {
                using (var b = new SolidBrush(Color.FromArgb(238, 241, 245))) g.FillRectangle(b, r);
                using (var p = new Pen(Theme.Line2)) g.DrawRectangle(p, r.X, r.Y, r.Width, r.Height);
                return;
            }
            float s = Math.Max(0.55f, Math.Min(r.Width / 800f, r.Height / 460f));
            Color acc = e.SmartAccent.A == 0 ? Color.FromArgb(0, 208, 156) : e.SmartAccent;
            var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter };
            var font = Theme.F(Math.Max(6f, 14f * s), FontStyle.Bold);
            var small = Theme.F(Math.Max(6f, 12f * s), FontStyle.Regular);

            if (e.SmartLayout == SmartLayoutKind.List)
            {
                float pad = 10 * s, gap = 8 * s;
                float h = Math.Max(24, (r.Height - pad * 2 - gap * (items.Count - 1)) / items.Count);
                for (int i = 0; i < items.Count; i++)
                {
                    var box = new RectangleF(r.X + pad, r.Y + pad + i * (h + gap), r.Width - pad * 2, h);
                    using (var b = new SolidBrush(Color.FromArgb(26, acc))) g.FillRectangle(b, box);
                    using (var pen = new Pen(acc, Math.Max(1, 1.2f * s))) g.DrawRectangle(pen, box.X, box.Y, box.Width, box.Height);
                    g.FillRectangle(new SolidBrush(acc), box.X, box.Y, 6 * s, box.Height);
                    g.DrawString(items[i] ?? "", font, Brushes.Black,
                        new RectangleF(box.X + 14 * s, box.Y + 2, box.Width - 20 * s, box.Height - 4), fmt);
                }
            }
            else if (e.SmartLayout == SmartLayoutKind.Process)
            {
                float pad = 10 * s, gap = 10 * s;
                float w = Math.Max(30, (r.Width - pad * 2 - gap * (items.Count - 1)) / items.Count);
                float h = Math.Max(40, r.Height - pad * 2 - 20 * s);
                for (int i = 0; i < items.Count; i++)
                {
                    var box = new RectangleF(r.X + pad + i * (w + gap), r.Y + pad + 10 * s, w, h);
                    using (var b = new SolidBrush(Color.FromArgb(26, acc))) g.FillRectangle(b, box);
                    using (var pen = new Pen(acc, Math.Max(1, 1.2f * s))) g.DrawRectangle(pen, box.X, box.Y, box.Width, box.Height);
                    g.DrawString(items[i] ?? "", font, Brushes.Black,
                        new RectangleF(box.X + 6 * s, box.Y + 24 * s, box.Width - 12 * s, box.Height - 28 * s), fmt);
                    using (var b = new SolidBrush(acc))
                        g.DrawString((i + 1).ToString(), small, b, new RectangleF(box.X + 8 * s, box.Y + 4 * s, box.Width - 16 * s, 22 * s), fmt);
                }
            }
            else if (e.SmartLayout == SmartLayoutKind.Cycle)
            {
                float cx = r.X + r.Width / 2f, cy = r.Y + r.Height / 2f;
                float rad = Math.Min(r.Width, r.Height) * 0.31f;
                float bw = Math.Min(160 * s, r.Width * 0.26f), bh = Math.Min(64 * s, r.Height * 0.22f);
                using (var pen = new Pen(Color.FromArgb(0, acc), Math.Max(1, 1.5f * s)))
                    g.DrawEllipse(pen, cx - rad, cy - rad, rad * 2, rad * 2);
                for (int i = 0; i < items.Count; i++)
                {
                    float ang = (float)(-Math.PI / 2 + i * 2 * Math.PI / items.Count);
                    float x = cx + (float)Math.Cos(ang) * rad - bw / 2;
                    float y = cy + (float)Math.Sin(ang) * rad - bh / 2;
                    var box = new RectangleF(x, y, bw, bh);
                    using (var b = new SolidBrush(Color.FromArgb(30, acc))) g.FillRectangle(b, box);
                    using (var pen = new Pen(acc, Math.Max(1, 1.2f * s))) g.DrawRectangle(pen, box.X, box.Y, box.Width, box.Height);
                    g.DrawString(items[i] ?? "", font, Brushes.Black,
                        new RectangleF(box.X + 6 * s, box.Y + 4, box.Width - 12 * s, box.Height - 8), fmt);
                }
            }
            else
            {
                float pad = 8 * s;
                float rootW = Math.Min(r.Width * 0.36f, 360 * s), rootH = Math.Min(r.Height * 0.24f, 72 * s);
                var root = new RectangleF(r.X + (r.Width - rootW) / 2, r.Y + pad, rootW, rootH);
                DrawSmartBox(g, root, acc, items.Count > 0 ? items[0] : "", font, fmt, s);
                int kids = Math.Min(items.Count - 1, 6);
                if (kids > 0)
                {
                    float gap = 10 * s;
                    float kw = (r.Width - pad * 2 - gap * (kids - 1)) / kids;
                    float kh = Math.Min(r.Height * 0.28f, 72 * s);
                    float ky = r.Y + r.Height - pad - kh;
                    using (var pen = new Pen(acc, Math.Max(1, 1.2f * s)))
                    {
                        g.DrawLine(pen, root.X + root.Width / 2, root.Bottom, root.X + root.Width / 2, root.Bottom + 14 * s);
                        float bx = r.X + pad;
                        g.DrawLine(pen, bx + kw / 2, root.Bottom + 14 * s, r.X + pad + (kids - 1) * (kw + gap) + kw / 2, root.Bottom + 14 * s);
                    }
                    for (int i = 0; i < kids; i++)
                    {
                        float x = r.X + pad + i * (kw + gap);
                        var box = new RectangleF(x, ky, kw, kh);
                        using (var pen = new Pen(acc, Math.Max(1, 1.2f * s)))
                            g.DrawLine(pen, x + kw / 2, root.Bottom + 14 * s, x + kw / 2, ky);
                        DrawSmartBox(g, box, acc, items[i + 1], font, fmt, s);
                    }
                }
            }
        }

        private static void DrawSmartBox(Graphics g, RectangleF box, Color acc, string text, Font font, StringFormat fmt, float s)
        {
            using (var b = new SolidBrush(Color.FromArgb(30, acc))) g.FillRectangle(b, box);
            using (var pen = new Pen(acc, Math.Max(1, 1.2f * s))) g.DrawRectangle(pen, box.X, box.Y, box.Width, box.Height);
            g.DrawString(text ?? "", font, Brushes.Black,
                new RectangleF(box.X + 6 * s, box.Y + 4, box.Width - 12 * s, box.Height - 8), fmt);
        }

        private static readonly Color[] ChartPalette = new Color[]
        {
            Color.FromArgb(0,208,156), Color.FromArgb(64,132,255), Color.FromArgb(255,166,64),
            Color.FromArgb(226,82,112), Color.FromArgb(142,104,232), Color.FromArgb(44,190,220)
        };

        private static void PaintChart(Graphics g, ShEle e, RectangleF r)
        {
            using (var bg = new SolidBrush(Color.White)) g.FillRectangle(bg, r);
            using (var p = new Pen(Color.FromArgb(214, 220, 228))) g.DrawRectangle(p, r.X, r.Y, r.Width - 1, r.Height - 1);
            float s = Math.Max(0.5f, r.Width / 620f);
            var titleFont = Theme.F(Math.Max(8f, 12f * s), FontStyle.Bold);
            string title = string.IsNullOrEmpty(e.ChartTitle) ? "图表" : e.ChartTitle;
            var ts = g.MeasureString(title, titleFont);
            using (var b = new SolidBrush(Theme.Ink))
                g.DrawString(title, titleFont, b, r.X + (r.Width - ts.Width) / 2, r.Y + 8 * s);

            int n = Math.Min(e.ChartCats.Count, e.ChartVals.Count);
            if (n == 0)
            {
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString("图表没有数据", Theme.F(10f), b, r.X + 20, r.Y + r.Height / 2);
                return;
            }

            var plot = new RectangleF(r.X + 54 * s, r.Y + 42 * s, Math.Max(10, r.Width - 70 * s), Math.Max(10, r.Height - 82 * s));
            if (e.ChartKind == PptChartKind.Pie)
            {
                float size = Math.Min(plot.Width - 120 * s, plot.Height);
                var pie = new RectangleF(plot.X + 8 * s, plot.Y + (plot.Height - size) / 2, size, size);
                float sum = 0;
                for (int i = 0; i < n; i++) sum += Math.Max(0, (float)e.ChartVals[i]);
                float start = -90f;
                for (int i = 0; i < n; i++)
                {
                    float sweep = sum > 0 ? (float)Math.Max(0, e.ChartVals[i]) / sum * 360f : 0;
                    if (sweep <= 0) continue;
                    using (var b = new SolidBrush(ChartPalette[i % ChartPalette.Length]))
                        g.FillPie(b, pie.X, pie.Y, pie.Width, pie.Height, start, sweep);
                    start += sweep;
                }
                if (e.ChartLegend)
                {
                    float lx = pie.Right + 16 * s;
                    for (int i = 0; i < Math.Min(n, 9); i++)
                    {
                        float y = plot.Y + i * 22 * s;
                        using (var b = new SolidBrush(ChartPalette[i % ChartPalette.Length]))
                            g.FillRectangle(b, lx, y + 4 * s, 10 * s, 10 * s);
                        using (var b = new SolidBrush(Theme.Muted))
                            g.DrawString(e.ChartCats[i], Theme.F(Math.Max(6.5f, 8.5f * s)), b, lx + 14 * s, y);
                    }
                }
                return;
            }

            double min = 0, max = 0;
            for (int i = 0; i < n; i++) { if (e.ChartVals[i] > max) max = e.ChartVals[i]; if (e.ChartVals[i] < min) min = e.ChartVals[i]; }
            if (max == min) max = min + 1;
            double span = max - min;
            max += span * 0.08;
            span = max - min;

            var grid = new Pen(Color.FromArgb(232, 236, 241));
            var axis = new Pen(Color.FromArgb(198, 206, 216));
            for (int i = 0; i <= 4; i++)
            {
                float y = plot.Bottom - plot.Height * i / 4f;
                g.DrawLine(i == 0 ? axis : grid, plot.Left, y, plot.Right, y);
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString(Fmt(min + span * i / 4), Theme.F(Math.Max(6.5f, 8f * s)), b, plot.Left - 42 * s, y - 7 * s);
            }
            g.DrawLine(axis, plot.Left, plot.Top, plot.Left, plot.Bottom);
            float slot = plot.Width / n;
            float y0 = (float)(plot.Bottom - (0 - min) / span * plot.Height);

            if (e.ChartKind == PptChartKind.Line || e.ChartKind == PptChartKind.Area)
            {
                var pts = new PointF[n];
                for (int i = 0; i < n; i++)
                    pts[i] = new PointF(plot.Left + slot * (i + 0.5f), (float)(plot.Bottom - (e.ChartVals[i] - min) / span * plot.Height));
                if (e.ChartKind == PptChartKind.Area)
                {
                    var poly = new PointF[n + 2];
                    poly[0] = new PointF(plot.Left, y0);
                    for (int i = 0; i < n; i++) poly[i + 1] = pts[i];
                    poly[n + 1] = new PointF(plot.Right, y0);
                    using (var b = new SolidBrush(Color.FromArgb(85, ChartPalette[0]))) g.FillPolygon(b, poly);
                }
                using (var b = new SolidBrush(ChartPalette[0])) g.FillEllipse(b, pts[0].X - 3, pts[0].Y - 3, 6, 6);
                using (var p = new Pen(ChartPalette[0], Math.Max(1.5f, 2f * s))) g.DrawLines(p, pts);
            }
            else
            {
                float bw = Math.Max(3f, slot * 0.58f);
                for (int i = 0; i < n; i++)
                {
                    float x = plot.Left + slot * i + (slot - bw) / 2;
                    float yv = (float)(plot.Bottom - (e.ChartVals[i] - min) / span * plot.Height);
                    using (var b = new SolidBrush(ChartPalette[i % ChartPalette.Length]))
                        g.FillRectangle(b, x, Math.Min(y0, yv), bw, Math.Max(1, Math.Abs(y0 - yv)));
                }
            }

            float catFontSize = Math.Max(6.5f, 8.5f * s);
            for (int i = 0; i < n; i++)
            {
                string cat = e.ChartCats[i];
                var sz = g.MeasureString(cat, Theme.F(catFontSize));
                if (sz.Width > slot) cat = cat.Length > 3 ? cat.Substring(0, Math.Min(3, cat.Length)) + "…" : cat;
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString(cat, Theme.F(catFontSize), b, plot.Left + slot * i + (slot - g.MeasureString(cat, Theme.F(catFontSize)).Width) / 2, plot.Bottom + 4 * s);
            }
        }

        private static string Fmt(double v)
        {
            if (Math.Abs(v) >= 1000000) return (v / 1000000).ToString("0.#") + "M";
            if (Math.Abs(v) >= 1000) return (v / 1000).ToString("0.#") + "k";
            return v.ToString("0.##");
        }

        private static float CropVal(float v)
        {
            if (float.IsNaN(v) || v < 0f) return 0f;
            return v > 0.48f ? 0.48f : v;
        }
    }
}

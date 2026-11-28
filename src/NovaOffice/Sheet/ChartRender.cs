using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using NovaOffice.Core;

namespace NovaOffice.Sheet
{
    /// <summary>表格内嵌图表的数据提取与 GDI+ 绘制，编辑区 / 打印 / PDF 共用。</summary>
    public static class ChartRender
    {
        private static readonly Color[] Palette = new Color[]
        {
            Color.FromArgb(0,208,156), Color.FromArgb(64,132,255), Color.FromArgb(255,166,64),
            Color.FromArgb(226,82,112), Color.FromArgb(142,104,232), Color.FromArgb(44,190,220),
            Color.FromArgb(240,214,72), Color.FromArgb(120,190,110)
        };

        public class Data
        {
            public readonly List<string> Categories = new List<string>();
            public readonly List<double> Values = new List<double>();
            public string SeriesName = "数值";
            public int StartRow;
            public bool HasValues { get { return Values.Count > 0; } }
        }

        public static Data Extract(SheetModel sh, SheetChart ch, CalcEngine calc)
        {
            var d = new Data();
            try
            {
                int r1 = Math.Min(ch.R1, ch.R2), r2 = Math.Max(ch.R1, ch.R2);
                int c1 = Math.Min(ch.C1, ch.C2), c2 = Math.Max(ch.C1, ch.C2);
                bool single = c1 == c2;

                int catCol = c1;
                int valCol = c2;
                int start = r1;
                if (!single && r2 > r1)
                {
                    string h0 = CellText(calc, sh, r1, catCol);
                    string h1 = CellText(calc, sh, r1, valCol);
                    double tmp;
                    if (!double.TryParse(h1, NumberStyles.Any, CultureInfo.CurrentCulture, out tmp))
                    {
                        d.SeriesName = h1.Length > 0 ? h1 : "数值";
                        start = r1 + 1;
                    }
                }
                d.StartRow = start;
                for (int r = start; r <= r2; r++)
                {
                    double v;
                    if (!TryNumber(calc, sh, r, valCol, out v)) continue;
                    d.Values.Add(v);
                    string cat = single ? "第 " + (d.Values.Count) + " 项" : CellText(calc, sh, r, catCol);
                    if (cat.Length == 0) cat = SheetUtil.ColumnName(catCol) + (r + 1);
                    d.Categories.Add(cat);
                }
            }
            catch { }
            return d;
        }

        private static string CellText(CalcEngine calc, SheetModel sh, int r, int c)
        {
            try { return (calc.Display(sh, r, c) ?? "").Trim(); }
            catch { return ""; }
        }

        private static bool TryNumber(CalcEngine calc, SheetModel sh, int r, int c, out double v)
        {
            v = 0;
            string s = CellText(calc, sh, r, c);
            if (s.Length == 0) return false;
            s = s.Replace("¥", "").Replace("$", "").Replace("%", "").Replace(",", "").Trim();
            if (!double.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, out v))
                if (!double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return false;
            return true;
        }

        public static void Paint(Graphics g, SheetModel sh, SheetChart ch, CalcEngine calc, Rectangle bounds, bool selected)
        {
            var d = Extract(sh, ch, calc);
            float scale = Math.Max(0.7f, Math.Min(bounds.Width / 520f, bounds.Height / 320f));
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            using (var bg = new SolidBrush(Color.White)) g.FillRectangle(bg, bounds);
            using (var p = new Pen(selected ? Theme.Accent : Color.FromArgb(210, 216, 224), selected ? 2f : 1f))
                g.DrawRectangle(p, bounds.X, bounds.Y, bounds.Width - 1, bounds.Height - 1);

            int left = (int)(54 * scale), top = (int)(40 * scale), right = (int)(16 * scale), bottom = (int)(38 * scale);
            var plot = new Rectangle(bounds.X + left, bounds.Y + top,
                Math.Max(10, bounds.Width - left - right), Math.Max(10, bounds.Height - top - bottom));
            if (bounds.Width < 140 || bounds.Height < 100) return;

            var titleFont = Theme.F(Math.Max(8f, 11f * scale), FontStyle.Bold);
            string title = string.IsNullOrEmpty(ch.Title) ? ch.KindName : ch.Title;
            var ts = g.MeasureString(title, titleFont);
            using (var b = new SolidBrush(Theme.Ink))
                g.DrawString(title, titleFont, b, bounds.X + (bounds.Width - ts.Width) / 2, bounds.Y + 8 * scale);

            if (!d.HasValues)
            {
                using (var b = new SolidBrush(Theme.Muted))
                {
                    var s = "所选区域没有数值";
                    var f = Theme.F(10f);
                    var sz = g.MeasureString(s, f);
                    g.DrawString(s, f, b, bounds.X + (bounds.Width - sz.Width) / 2, bounds.Y + bounds.Height / 2 - 8);
                }
                return;
            }

            if (ch.Kind == SheetChartKind.Pie)
            {
                PaintPie(g, d, plot, scale, ch.ShowLegend);
                return;
            }

            double min = 0, max = 0;
            foreach (double v in d.Values) { if (v > max) max = v; if (v < min) min = v; }
            if (max == min) max = min + 1;
            double span = max - min;
            if (span < 1e-9) span = 1;
            max += span * 0.08;
            if (max > 0) max = Math.Max(max, 0);
            span = max - min;

            var gridPen = new Pen(Color.FromArgb(232, 236, 241));
            var axisPen = new Pen(Color.FromArgb(196, 204, 214));
            var labelFont = Theme.F(Math.Max(6.5f, 8f * scale));
            for (int i = 0; i <= 4; i++)
            {
                float y = plot.Bottom - plot.Height * i / 4f;
                g.DrawLine(i == 0 ? axisPen : gridPen, plot.Left, y, plot.Right, y);
                double val = min + span * i / 4;
                string s = Format(val);
                var sz = g.MeasureString(s, labelFont);
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString(s, labelFont, b, plot.Left - sz.Width - 5, y - sz.Height / 2);
            }
            g.DrawLine(axisPen, plot.Left, plot.Top, plot.Left, plot.Bottom);

            float y0 = (float)(plot.Bottom - (0 - min) / span * plot.Height);
            if (y0 >= plot.Top && y0 <= plot.Bottom && min < 0)
                g.DrawLine(axisPen, plot.Left, y0, plot.Right, y0);

            int n = d.Values.Count;
            float slot = plot.Width / Math.Max(1, n);
            var catFont = Theme.F(Math.Max(6.5f, 8f * scale));
            for (int i = 0; i < n; i++)
            {
                string cat = d.Categories[i];
                if (n > 12 && i % 2 == 1) continue;
                var sz = g.MeasureString(cat, catFont);
                if (sz.Width > slot + 12) cat = Trim(cat, slot, g, catFont);
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString(cat, catFont, b, plot.Left + slot * i + (slot - g.MeasureString(cat, catFont).Width) / 2, plot.Bottom + 5);
            }

            if (ch.Kind == SheetChartKind.Line)
            {
                var pts = new List<PointF>();
                for (int i = 0; i < n; i++)
                    pts.Add(new PointF(plot.Left + slot * (i + 0.5f),
                        (float)(plot.Bottom - (d.Values[i] - min) / span * plot.Height)));
                using (var pen = new Pen(Palette[0], Math.Max(1.5f, 2.2f * scale)))
                    g.DrawLines(pen, pts.ToArray());
                using (var b = new SolidBrush(Palette[0]))
                {
                    float r = Math.Max(2f, 3.2f * scale);
                    foreach (var p in pts) g.FillEllipse(b, p.X - r, p.Y - r, r * 2, r * 2);
                }
            }
            else if (ch.Kind == SheetChartKind.Area)
            {
                var pts = new List<PointF>();
                for (int i = 0; i < n; i++)
                    pts.Add(new PointF(plot.Left + slot * (i + 0.5f),
                        (float)(plot.Bottom - (d.Values[i] - min) / span * plot.Height)));
                pts.Insert(0, new PointF(plot.Left, y0));
                pts.Add(new PointF(plot.Right, y0));
                using (var b = new SolidBrush(Color.FromArgb(90, Palette[0])))
                    g.FillPolygon(b, pts.ToArray());
                using (var pen = new Pen(Palette[0], Math.Max(1.5f, 2.2f * scale)))
                    g.DrawLines(pen, pts.ToArray());
            }
            else
            {
                float barW = Math.Max(3f, slot * 0.55f);
                for (int i = 0; i < n; i++)
                {
                    float x = plot.Left + slot * i + (slot - barW) / 2;
                    float yv = (float)(plot.Bottom - (d.Values[i] - min) / span * plot.Height);
                    float h = Math.Abs(y0 - yv);
                    if (h < 1) h = 1;
                    using (var b = new SolidBrush(Palette[i % Palette.Length]))
                        g.FillRectangle(b, x, Math.Min(y0, yv), barW, h);
                }
            }

            if (ch.ShowLegend && n > 0)
            {
                var legendFont = Theme.F(Math.Max(7f, 8.5f * scale));
                float lw = g.MeasureString(d.SeriesName, legendFont).Width + 18 * scale;
                float lx = bounds.Right - lw - 10 * scale, ly = bounds.Y + 9 * scale;
                using (var b = new SolidBrush(Palette[0]))
                    g.FillRectangle(b, lx, ly + 2, 10 * scale, 10 * scale);
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString(d.SeriesName, legendFont, b, lx + 14 * scale, ly);
            }

            if (selected)
            {
                int hs = Math.Max(8, (int)(10 * scale));
                var hr = new Rectangle(bounds.Right - hs - 2, bounds.Bottom - hs - 2, hs, hs);
                using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, hr);
                using (var p = new Pen(Color.White, 1f)) g.DrawRectangle(p, hr);
            }
        }

        private static void PaintPie(Graphics g, Data d, Rectangle plot, float scale, bool legend)
        {
            int n = d.Values.Count;
            float sum = 0;
            bool neg = false;
            foreach (double v in d.Values) { if (v < 0) neg = true; else sum += (float)v; }
            if (neg) sum = 0; 
            var area = plot;
            if (legend)
            {
                int legendW = (int)(150 * scale);
                area = new Rectangle(plot.X, plot.Y, Math.Max(20, plot.Width - legendW), plot.Height);
            }
            float size = Math.Min(area.Width, area.Height) - 8 * scale;
            var pie = new RectangleF(area.X + (area.Width - size) / 2, area.Y + (area.Height - size) / 2, size, size);
            float start = -90f;
            var labelFont = Theme.F(Math.Max(6.5f, 8f * scale));
            for (int i = 0; i < n; i++)
            {
                float sweep = sum > 0 ? (float)(Math.Max(0, d.Values[i]) / sum * 360) : 0;
                if (sweep <= 0) continue;
                using (var b = new SolidBrush(Palette[i % Palette.Length]))
                    g.FillPie(b, pie.X, pie.Y, pie.Width, pie.Height, start, sweep);
                using (var p = new Pen(Color.White, Math.Max(1f, 1.4f * scale)))
                    g.DrawArc(p, pie.X, pie.Y, pie.Width, pie.Height, start, sweep);
                if (sweep > 28)
                {
                    float mid = (start + sweep / 2) * (float)Math.PI / 180f;
                    float rr = size * 0.28f;
                    string pct = (sweep / 360f * 100f).ToString("0.#") + "%";
                    var sz = g.MeasureString(pct, labelFont);
                    using (var b = new SolidBrush(Color.White))
                        g.DrawString(pct, labelFont, b,
                            pie.X + pie.Width / 2 + (float)Math.Cos(mid) * rr - sz.Width / 2,
                            pie.Y + pie.Height / 2 + (float)Math.Sin(mid) * rr - sz.Height / 2);
                }
                start += sweep;
            }
            if (legend)
            {
                float lx = plot.Right - 150 * scale, ly = plot.Y + 8 * scale;
                int shown = Math.Min(n, 8);
                for (int i = 0; i < shown; i++)
                {
                    float y = ly + i * (18 * scale);
                    using (var b = new SolidBrush(Palette[i % Palette.Length]))
                        g.FillRectangle(b, lx, y + 3 * scale, 10 * scale, 10 * scale);
                    string s = Trim(d.Categories[i], 110 * scale, g, labelFont);
                    using (var b = new SolidBrush(Theme.Muted))
                        g.DrawString(s, labelFont, b, lx + 14 * scale, y);
                }
            }
        }

        private static string Trim(string s, float max, Graphics g, Font f)
        {
            if (g.MeasureString(s, f).Width <= max) return s;
            while (s.Length > 1 && g.MeasureString(s + "…", f).Width > max) s = s.Substring(0, s.Length - 1);
            return s + "…";
        }

        public static string Format(double v)
        {
            if (Math.Abs(v) >= 1000000) return (v / 1000000).ToString("0.#", CultureInfo.InvariantCulture) + "M";
            if (Math.Abs(v) >= 1000) return (v / 1000).ToString("0.#", CultureInfo.InvariantCulture) + "k";
            return v.ToString("0.##", CultureInfo.InvariantCulture);
        }
    }
}

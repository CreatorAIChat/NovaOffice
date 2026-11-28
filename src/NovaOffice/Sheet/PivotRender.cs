using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using NovaOffice.Core;

namespace NovaOffice.Sheet
{
    /// <summary>表格内嵌透视表：按行/列字段分组，对值字段求和、计数、平均、最大或最小。</summary>
    public static class PivotRender
    {
        public class Result
        {
            public readonly List<string> RowKeys = new List<string>();
            public readonly List<string> ColKeys = new List<string>();
            public readonly Dictionary<string, double> Values = new Dictionary<string, double>();
            public string RowName = "行";
            public string ColName = "列";
            public string ValueName = "值";
            public int DataRows;
        }

        private class Acc
        {
            public double Sum;
            public int Count;
            public double Min = double.MaxValue;
            public double Max = double.MinValue;
            public void Add(double v)
            {
                Sum += v; Count++;
                if (v < Min) Min = v;
                if (v > Max) Max = v;
            }
            public double Get(PivotAgg agg)
            {
                switch (agg)
                {
                    case PivotAgg.Count: return Count;
                    case PivotAgg.Average: return Count == 0 ? 0 : Sum / Count;
                    case PivotAgg.Max: return Count == 0 ? 0 : Max;
                    case PivotAgg.Min: return Count == 0 ? 0 : Min;
                    default: return Sum;
                }
            }
        }

        public static Result Build(SheetModel sh, SheetPivot p, CalcEngine calc)
        {
            var res = new Result();
            if (p == null) return res;
            int r1 = Math.Min(p.R1, p.R2), r2 = Math.Max(p.R1, p.R2);
            int c1 = Math.Min(p.C1, p.C2), c2 = Math.Max(p.C1, p.C2);
            int rowCol = Clamp(p.RowField, c1, c2);
            int colCol = p.ColField < 0 ? -1 : Clamp(p.ColField, c1, c2);
            int valCol = p.ValueField < 0 ? c2 : Clamp(p.ValueField, c1, c2);

            bool hasHeader = r2 > r1;
            if (hasHeader)
            {
                double probe;
                hasHeader = !TryNumber(calc, sh, r1, valCol, out probe);
            }
            int start = hasHeader ? r1 + 1 : r1;
            res.RowName = hasHeader ? CellText(calc, sh, r1, rowCol) : SheetUtil.ColumnName(rowCol);
            res.ColName = colCol < 0 ? "值" : (hasHeader ? CellText(calc, sh, r1, colCol) : SheetUtil.ColumnName(colCol));
            res.ValueName = hasHeader ? CellText(calc, sh, r1, valCol) : SheetUtil.ColumnName(valCol);
            if (res.RowName.Length == 0) res.RowName = SheetUtil.ColumnName(rowCol);
            if (res.ColName.Length == 0) res.ColName = colCol < 0 ? "值" : SheetUtil.ColumnName(colCol);
            if (res.ValueName.Length == 0) res.ValueName = SheetUtil.ColumnName(valCol);

            var accs = new Dictionary<string, Acc>();
            var order = new List<string[]>();
            for (int r = start; r <= r2; r++)
            {
                string rk = CellText(calc, sh, r, rowCol);
                string ck = colCol < 0 ? "值" : CellText(calc, sh, r, colCol);
                if (rk.Length == 0) rk = "（空白）";
                if (ck.Length == 0) ck = "（空白）";
                double v = 0;
                bool numeric = TryNumber(calc, sh, r, valCol, out v);
                if (!numeric && p.Agg != PivotAgg.Count) continue;
                if (p.Agg == PivotAgg.Count) v = 1;
                if (!res.RowKeys.Contains(rk)) res.RowKeys.Add(rk);
                if (!res.ColKeys.Contains(ck)) res.ColKeys.Add(ck);
                string key = rk + "\u0001" + ck;
                Acc a;
                if (!accs.TryGetValue(key, out a)) { a = new Acc(); accs[key] = a; order.Add(new[] { rk, ck }); }
                a.Add(v);
                res.DataRows++;
            }
            foreach (var kv in accs) res.Values[kv.Key] = kv.Value.Get(p.Agg);
            return res;
        }

        private static int Clamp(int v, int a, int b)
        {
            return Math.Max(a, Math.Min(b, v));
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

        public static void Paint(Graphics g, SheetModel sh, SheetPivot p, CalcEngine calc, Rectangle bounds, bool selected)
        {
            var res = Build(sh, p, calc);
            float scale = Math.Max(0.7f, Math.Min(bounds.Width / 560f, bounds.Height / 340f));
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            using (var bg = new SolidBrush(Color.White)) g.FillRectangle(bg, bounds);
            using (var pen = new Pen(selected ? Theme.Accent : Color.FromArgb(210, 216, 224), selected ? 2f : 1f))
                g.DrawRectangle(pen, bounds.X, bounds.Y, bounds.Width - 1, bounds.Height - 1);
            if (bounds.Width < 140 || bounds.Height < 100) return;

            var titleFont = Theme.F(Math.Max(8f, 11.5f * scale), FontStyle.Bold);
            var subFont = Theme.F(Math.Max(7f, 8f * scale), FontStyle.Regular);
            var headFont = Theme.F(Math.Max(7f, 8.5f * scale), FontStyle.Bold);
            var bodyFont = Theme.F(Math.Max(7f, 8.5f * scale), FontStyle.Regular);

            string title = string.IsNullOrWhiteSpace(p.Title) ? "NOVA 透视表" : p.Title;
            g.DrawString(title, titleFont, Brushes.Black, bounds.X + 12 * scale, bounds.Y + 8 * scale);
            string sub = p.RangeRef + "   ·   " + p.AggName + " " + res.ValueName + "   ·   " + res.DataRows + " 行";
            using (var b = new SolidBrush(Theme.Muted))
                g.DrawString(sub, subFont, b, bounds.X + 12 * scale, bounds.Y + (10 + 17) * scale);

            int top = (int)(bounds.Y + 46 * scale);
            int headH = (int)(24 * scale);
            int rowW = (int)(Math.Max(90, bounds.Width * 0.32f));
            int gridLeft = bounds.X + (int)(10 * scale);
            int gridRight = bounds.Right - (int)(10 * scale);
            int colW = res.ColKeys.Count == 0 ? gridRight - gridLeft - rowW : (gridRight - gridLeft - rowW) / Math.Max(1, res.ColKeys.Count);
            colW = Math.Max(34, colW);
            int maxRows = Math.Max(1, (bounds.Bottom - top - headH - (int)(22 * scale)) / Math.Max(18, (int)(22 * scale)));
            int showRows = Math.Min(res.RowKeys.Count, maxRows);

            using (var headBg = new SolidBrush(Color.FromArgb(238, 242, 247)))
                g.FillRectangle(headBg, gridLeft, top, gridRight - gridLeft, headH);
            using (var pen = new Pen(Color.FromArgb(210, 216, 224)))
            {
                g.DrawRectangle(pen, gridLeft, top, gridRight - gridLeft, headH);
                for (int i = 0; i <= res.ColKeys.Count; i++)
                {
                    int x = gridLeft + rowW + i * colW;
                    if (i > 0 || res.ColKeys.Count > 0) g.DrawLine(pen, x, top, x, top + headH);
                }
            }
            g.DrawString(res.RowName, headFont, Brushes.Black, new RectangleF(gridLeft + 5, top + 4, rowW - 10, headH - 6), Fmt(false));
            if (res.ColKeys.Count == 0)
                g.DrawString("值", headFont, Brushes.Black, new RectangleF(gridLeft + rowW + 5, top + 4, colW - 10, headH - 6), Fmt(false));
            else
            {
                for (int i = 0; i < res.ColKeys.Count && i < 8; i++)
                    g.DrawString(res.ColKeys[i], headFont, Brushes.Black,
                        new RectangleF(gridLeft + rowW + i * colW + 5, top + 4, colW - 10, headH - 6), Fmt(false));
            }

            int y = top + headH;
            var linePen = new Pen(Color.FromArgb(225, 230, 236));
            for (int ri = 0; ri < showRows; ri++)
            {
                if ((ri & 1) == 1)
                    using (var b = new SolidBrush(Color.FromArgb(250, 251, 253)))
                        g.FillRectangle(b, gridLeft, y, gridRight - gridLeft, (int)(22 * scale));
                g.DrawString(res.RowKeys[ri], bodyFont, Brushes.Black, new RectangleF(gridLeft + 5, y + 3, rowW - 10, (int)(20 * scale)), Fmt(false));
                for (int ci = 0; ci < res.ColKeys.Count && ci < 8; ci++)
                {
                    string key = res.RowKeys[ri] + "\u0001" + res.ColKeys[ci];
                    double v = res.Values.ContainsKey(key) ? res.Values[key] : 0;
                    string text = FormatValue(v, p.Agg);
                    g.DrawString(text, bodyFont, Brushes.Black,
                        new RectangleF(gridLeft + rowW + ci * colW + 4, y + 3, colW - 8, (int)(20 * scale)), Fmt(true));
                }
                if (res.ColKeys.Count == 0)
                {
                    double total = 0;
                    bool any = false;
                    for (int ci = 0; ci < res.ColKeys.Count; ci++)
                    {
                        string key = res.RowKeys[ri] + "\u0001" + res.ColKeys[ci];
                        if (res.Values.ContainsKey(key)) { total += res.Values[key]; any = true; }
                    }
                    if (res.ColKeys.Count == 0)
                    {
                        string key = res.RowKeys[ri] + "\u0001值";
                        if (res.Values.ContainsKey(key)) { total = res.Values[key]; any = true; }
                    }
                    if (any)
                        g.DrawString(FormatValue(total, p.Agg), bodyFont, Brushes.Black,
                            new RectangleF(gridLeft + rowW + 4, y + 3, colW - 8, (int)(20 * scale)), Fmt(true));
                }
                g.DrawLine(linePen, gridLeft, y + (int)(22 * scale), gridRight, y + (int)(22 * scale));
                y += (int)(22 * scale);
            }
            if (res.RowKeys.Count > showRows)
            {
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString("另有 " + (res.RowKeys.Count - showRows) + " 行，可拖动右下角放大", subFont, b,
                        gridLeft + 6, y + 3);
            }
            if (res.RowKeys.Count == 0)
            {
                using (var b = new SolidBrush(Theme.Muted))
                    g.DrawString("所选区域没有可汇总的数据", bodyFont, b, gridLeft + 8, y + 8);
            }
            if (selected)
            {
                using (var b = new SolidBrush(Theme.Accent))
                    g.FillRectangle(b, bounds.Right - 10, bounds.Bottom - 10, 8, 8);
            }
            linePen.Dispose();
        }

        private static StringFormat Fmt(bool right)
        {
            var f = new StringFormat(StringFormat.GenericTypographic)
            {
                Trimming = StringTrimming.EllipsisCharacter,
                FormatFlags = StringFormatFlags.NoWrap
            };
            if (right) f.Alignment = StringAlignment.Far;
            return f;
        }

        public static string FormatValue(double v, PivotAgg agg)
        {
            if (agg == PivotAgg.Count) return ((int)Math.Round(v)).ToString();
            if (Math.Abs(v - Math.Round(v)) < 1e-9) return v.ToString("N0");
            return v.ToString("N2");
        }
    }
}

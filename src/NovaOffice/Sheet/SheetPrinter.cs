using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using NovaOffice.Core;

namespace NovaOffice.Sheet
{
    /// <summary>表格打印/PDF 渲染：按列与行分页，保留加粗、斜体、填充、字色、对齐与数字格式。</summary>
    public static class SheetPrinter
    {
        private const float PageW = 842f;
        private const float PageH = 595f;
        private const float Margin = 28f;
        private const float ColW = 104f;
        private const float HeaderH = 24f;
        private const float RowH = 27f;
        private const float TitleH = 30f;

        public static List<Bitmap> RenderPages(Workbook wb, float scale)
        {
            if (wb == null) wb = Workbook.CreateEmpty();
            scale = Math.Max(1f, Math.Min(3f, scale));
            var sh = wb.Current;
            var calc = new CalcEngine(wb);
            var pages = new List<Bitmap>();

            int usedRows = Math.Max(0, sh.UsedRows);
            int usedCols = Math.Max(0, sh.UsedCols);
            int totalRows = Math.Max(12, usedRows + 1);
            int totalCols = Math.Max(6, usedCols + 1);

            int perPageCols = Math.Max(1, (int)Math.Floor((PageW - Margin * 2) / ColW));
            int perPageRows = Math.Max(1, (int)Math.Floor((PageH - Margin * 2 - TitleH - HeaderH) / RowH));

            for (int rowStart = 0; rowStart < totalRows; rowStart += perPageRows)
            {
                for (int colStart = 0; colStart < totalCols; colStart += perPageCols)
                {
                    int rowEnd = Math.Min(totalRows, rowStart + perPageRows);
                    int colEnd = Math.Min(totalCols, colStart + perPageCols);
                    var bmp = new Bitmap((int)Math.Ceiling(PageW * scale), (int)Math.Ceiling(PageH * scale));
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.White);
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                        g.ScaleTransform(scale, scale);
                        DrawPage(g, wb, sh, calc, rowStart, rowEnd, colStart, colEnd);
                    }
                    pages.Add(bmp);
                }
            }
            return pages;
        }

        private static void DrawPage(Graphics g, Workbook wb, SheetModel sh, CalcEngine calc,
            int rowStart, int rowEnd, int colStart, int colEnd)
        {
            using (var titleFont = new Font(Theme.UiFamily, 13f, FontStyle.Bold, GraphicsUnit.Point))
            using (var titleBrush = new SolidBrush(Color.FromArgb(24, 28, 35)))
                g.DrawString(AppInfo.Product + "  ·  " + sh.Name, titleFont, titleBrush, Margin, Margin);

            using (var small = new Font(Theme.UiFamily, 8f, GraphicsUnit.Point))
            using (var muted = new SolidBrush(Color.FromArgb(120, 132, 146)))
            {
                string range = SheetUtil.ColumnName(colStart) + (rowStart + 1) + " - " +
                    SheetUtil.ColumnName(Math.Max(colStart, colEnd - 1)) + rowEnd;
                g.DrawString(range, small, muted, PageW - Margin - 150, Margin + 4);
            }

            float gridTop = Margin + TitleH;
            float gridLeft = Margin;
            float colW = (PageW - Margin * 2) / Math.Max(1, colEnd - colStart);
            float rowH = (PageH - Margin * 2 - TitleH - HeaderH) / Math.Max(1, rowEnd - rowStart);
            rowH = Math.Min(RowH, rowH);

            using (var headerBrush = new SolidBrush(Color.FromArgb(238, 241, 245)))
            using (var linePen = new Pen(Color.FromArgb(203, 210, 218), 1f))
            using (var headerFont = new Font(Theme.UiFamily, 8.5f, FontStyle.Bold, GraphicsUnit.Point))
            using (var headerText = new SolidBrush(Color.FromArgb(72, 82, 96)))
            {
                g.FillRectangle(headerBrush, gridLeft, gridTop, colW * (colEnd - colStart), HeaderH);
                g.DrawRectangle(linePen, gridLeft, gridTop, colW * (colEnd - colStart), HeaderH);
                for (int c = colStart; c < colEnd; c++)
                {
                    float x = gridLeft + (c - colStart) * colW;
                    g.DrawString(SheetUtil.ColumnName(c), headerFont, headerText, x + 8, gridTop + 5);
                    if (c > colStart) g.DrawLine(linePen, x, gridTop, x, gridTop + HeaderH);
                }

                for (int r = rowStart; r < rowEnd; r++)
                {
                    float y = gridTop + HeaderH + (r - rowStart) * rowH;
                    // 行号列绘制在表格左侧的窄条上
                    g.FillRectangle(headerBrush, gridLeft - 22, y, 22, rowH);
                    g.DrawRectangle(linePen, gridLeft - 22, y, 22, rowH);
                    using (var rowFont = new Font(Theme.UiFamily, 7.5f, GraphicsUnit.Point))
                    using (var rowBrush = new SolidBrush(Color.FromArgb(110, 120, 132)))
                        g.DrawString((r + 1).ToString(), rowFont, rowBrush, gridLeft - 18, y + 6);

                    for (int c = colStart; c < colEnd; c++)
                    {
                        float x = gridLeft + (c - colStart) * colW;
                        var rect = new RectangleF(x, y, colW, rowH);
                        var cell = sh.Peek(r, c);
                        if (cell != null && cell.Style.Bg.HasValue)
                        using (var bg = new SolidBrush(cell.Style.Bg.Value))
                            g.FillRectangle(bg, rect);
                        if (sh.IsCovered(r, c)) { /* 合并单元格的非锚点留空 */ }
                        else
                        {
                            string text = calc.Display(sh, r, c);
                            if (!string.IsNullOrEmpty(text))
                            {
                                var st = cell == null ? new CellStyle() : cell.Style;
                                using (var font = new Font(Theme.UiFamily, 9f,
                                    (st.Bold ? FontStyle.Bold : FontStyle.Regular) |
                                    (st.Italic ? FontStyle.Italic : FontStyle.Regular), GraphicsUnit.Point))
                                using (var brush = new SolidBrush(st.Fg ?? Color.FromArgb(34, 39, 47)))
                                {
                                    var sf = new StringFormat
                                    {
                                        Alignment = st.Align == CellAlign.Center ? StringAlignment.Center :
                                            (st.Align == CellAlign.Right ? StringAlignment.Far : StringAlignment.Near),
                                        LineAlignment = StringAlignment.Center,
                                        Trimming = StringTrimming.EllipsisCharacter,
                                        FormatFlags = StringFormatFlags.NoWrap
                                    };
                                    g.DrawString(text, font, brush,
                                        new RectangleF(rect.X + 5, rect.Y, rect.Width - 10, rect.Height), sf);
                                }
                            }
                        }
                        g.DrawRectangle(linePen, rect.X, rect.Y, rect.Width, rect.Height);
                    }
                }
            }
        }
    }
}

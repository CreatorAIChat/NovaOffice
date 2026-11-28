using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using NovaOffice.Core;

namespace NovaOffice.Doc
{
    /// <summary>把文字文档按分页渲染为位图，供打印预览与 PDF 导出使用。</summary>
    public static class DocPrinter
    {
        public static List<Bitmap> RenderPages(DocModel model, float scale)
        {
            if (model == null) model = DocModel.CreateBlank();
            var pages = new List<Bitmap>();
            var layout = new DocLayout();
            using (var measure = new Bitmap(4, 4))
            using (var mg = Graphics.FromImage(measure))
            {
                mg.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                layout.Build(model, mg);
            }

            scale = Math.Max(1f, Math.Min(3f, scale));
            for (int page = 0; page < layout.Pages; page++)
            {
                int w = (int)Math.Ceiling(DocLayout.PageW * scale);
                int h = (int)Math.Ceiling(DocLayout.PageH * scale);
                var bmp = new Bitmap(w, h);
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    g.ScaleTransform(scale, scale);
                    g.TranslateTransform(DocLayout.Margin, DocLayout.Margin);
                    DrawChrome(g, model, page, layout.Pages);

                    foreach (var line in layout.Lines)
                    {
                        if (line.Page != page) continue;
                        float ly = line.Y - page * DocLayout.ContentH;
                        if (line.Table != null)
                        {
                            DrawTable(g, line, ly);
                            continue;
                        }
                        if (line.Bullet && line.IsFirstOfPara)
                        {
                            using (var b = new SolidBrush(Color.FromArgb(45, 48, 55)))
                                g.FillEllipse(b, 10, ly + line.H * 0.38f, 6, 6);
                        }
                        DrawLineText(g, model, line, ly);
                    }
                }
                pages.Add(bmp);
            }
            return pages;
        }

        private static void DrawChrome(Graphics g, DocModel model, int page, int pages)
        {
            string header = Token(model.HeaderText, page + 1, pages);
            string footer = Token(model.FooterText, page + 1, pages);
            var font = DocFonts.Get(Theme.UiFamily, 9f, FontStyle.Regular);
            Color color = Color.FromArgb(125, 132, 142);
            var fmt = new StringFormat(StringFormat.GenericTypographic)
            {
                Trimming = StringTrimming.EllipsisCharacter,
                FormatFlags = StringFormatFlags.NoWrap
            };
            if (!string.IsNullOrEmpty(header))
            {
                using (var b = new SolidBrush(color))
                    g.DrawString(header, font, b, new RectangleF(0, -DocLayout.Margin + 16, DocLayout.ContentW, DocLayout.Margin - 22), fmt);
            }
            if (!string.IsNullOrEmpty(footer))
            {
                using (var b = new SolidBrush(color))
                    g.DrawString(footer, font, b, new RectangleF(0, DocLayout.ContentH + 20, DocLayout.ContentW * 0.72f, DocLayout.Margin - 22), fmt);
            }
            if (model.PageNumbers && !TokenExists(model.FooterText))
            {
                var right = new StringFormat(fmt) { Alignment = StringAlignment.Far };
                using (var b = new SolidBrush(color))
                    g.DrawString("第 " + (page + 1) + " / " + pages + " 页", font, b,
                        new RectangleF(0, DocLayout.ContentH + 20, DocLayout.ContentW, DocLayout.Margin - 22), right);
            }
        }

        private static string Token(string text, int page, int pages)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("{page}", page.ToString())
                       .Replace("{pages}", pages.ToString())
                       .Replace("{页码}", page.ToString())
                       .Replace("{总页数}", pages.ToString());
        }

        private static bool TokenExists(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return text.IndexOf("{page}", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("{pages}", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("{页码}", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("{总页数}", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static void DrawLineText(Graphics g, DocModel model, DLine line, float ly)
        {
            if (line.P < 0 || line.P >= model.Paras.Count) return;
            var para = model.Paras[line.P];
            if (line.Justified)
            {
                foreach (var ch in line.Chars)
                {
                    if (ch.Run < 0 || ch.Run >= para.Runs.Count) continue;
                    var run = para.Runs[ch.Run];
                    if (ch.C < 0 || ch.C >= run.Text.Length) continue;
                    var font = run.GetFont();
                    float fh = font.GetHeight(g);
                    float y = ly + Math.Max(0, (line.H - fh) / 2f);
                    using (var brush = new SolidBrush(run.Color))
                        g.DrawString(run.Text.Substring(ch.C, 1), font, brush, ch.X, y, StringFormat.GenericTypographic);
                }
                return;
            }

            int idx = 0;
            while (idx < line.Chars.Count)
            {
                int runIndex = line.Chars[idx].Run;
                int start = idx;
                while (idx < line.Chars.Count && line.Chars[idx].Run == runIndex) idx++;
                int charStart = line.Chars[start].C;
                int count = line.Chars[idx - 1].C - charStart + 1;
                if (runIndex < 0 || runIndex >= para.Runs.Count) continue;
                var run = para.Runs[runIndex];
                if (charStart < 0 || charStart + count > run.Text.Length) continue;
                string text = run.Text.Substring(charStart, count);
                if (text.Length == 0) continue;

                float x = line.Chars[start].X;
                var font = run.GetFont();
                float fh = font.GetHeight(g);
                float y = ly + Math.Max(0, (line.H - fh) / 2f);
                using (var brush = new SolidBrush(run.Color))
                    g.DrawString(text, font, brush, x, y, StringFormat.GenericTypographic);
            }
        }

        private static void DrawTable(Graphics g, DLine line, float ly)
        {
            var t = line.Table;
            if (t == null) return;
            float totalW = DocLayout.ContentW;
            for (int r = 0; r < t.Rows; r++)
            {
                float rh = t.RowHeight(r);
                float top = ly + t.RowTop(r);
                for (int c = 0; c < t.Cols; c++)
                {
                    float cw = totalW / t.Cols;
                    float x = c * cw;
                    var cell = new RectangleF(x, top, cw, rh);
                    using (var bg = new SolidBrush(r == 0 ? Color.FromArgb(238, 242, 247) : Color.White))
                        g.FillRectangle(bg, cell);
                    using (var pen = new Pen(Color.FromArgb(201, 208, 217), 1f))
                        g.DrawRectangle(pen, cell.X, cell.Y, cell.Width, cell.Height);

                    var font = DocFonts.Get(Theme.UiFamily, 10.5f, r == 0 ? FontStyle.Bold : FontStyle.Regular);
                    var fmt = new StringFormat
                    {
                        Alignment = StringAlignment.Near,
                        LineAlignment = StringAlignment.Center,
                        Trimming = StringTrimming.EllipsisCharacter
                    };
                    var textRect = new RectangleF(cell.X + DTable.CellPad, cell.Y,
                        Math.Max(0, cell.Width - DTable.CellPad * 2), cell.Height);
                    var state = g.Save();
                    g.SetClip(new RectangleF(cell.X + 2, cell.Y + 1,
                        Math.Max(0, cell.Width - 4), Math.Max(0, cell.Height - 2)));
                    using (var br = new SolidBrush(Color.FromArgb(38, 43, 52)))
                        g.DrawString(t.Get(r, c), font, br, textRect, fmt);
                    g.Restore(state);
                }
            }
        }
    }
}

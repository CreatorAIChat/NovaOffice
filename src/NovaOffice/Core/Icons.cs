using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace NovaOffice.Core
{
    /// <summary>全部矢量小图标，用 GDI+ 直接绘制，不依赖图片资源。</summary>
    public static class Icons
    {
        public static void Draw(Graphics g, string name, RectangleF r, Color color)
        {
            var state = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(r.X, r.Y);
            g.ScaleTransform(r.Width / 24f, r.Height / 24f);
            try
            {
                switch ((name ?? "").ToLowerInvariant())
                {
                    case "doc": Doc(g, color); break;
                    case "sheet": Sheet(g, color); break;
                    case "slide": Slide(g, color); break;
                    case "new": New(g, color); break;
                    case "open": Open(g, color); break;
                    case "save": Save(g, color); break;
                    case "undo": Undo(g, color, false); break;
                    case "redo": Undo(g, color, true); break;
                    case "bold": Glyph(g, "B", color, FontStyle.Bold, 14); break;
                    case "italic": Glyph(g, "I", color, FontStyle.Italic | FontStyle.Bold, 14); break;
                    case "underline": Underline(g, color); break;
                    case "alignleft": Align(g, color, 0); break;
                    case "aligncenter": Align(g, color, 1); break;
                    case "alignright": Align(g, color, 2); break;
                    case "bullet": Bullet(g, color); break;
                    case "color": ColorIcon(g, color); break;
                    case "fill": Fill(g, color); break;
                    case "sum": Glyph(g, "=", color, FontStyle.Bold, 13); break;
                    case "sortasc": SortIcon(g, color, true); break;
                    case "sortdesc": SortIcon(g, color, false); break;
                    case "table": Table(g, color); break;
                    case "insertrow": InsertRow(g, color); break;
                    case "insertcol": InsertCol(g, color); break;
                    case "delrow": DelRow(g, color); break;
                    case "delcol": DelCol(g, color); break;
                    case "delete": Trash(g, color); break;
                    case "text": Glyph(g, "T", color, FontStyle.Bold, 14); break;
                    case "rect": Rect(g, color); break;
                    case "ellipse": Ellipse(g, color); break;
                    case "image": Image(g, color); break;
                    case "play": Play(g, color); break;
                    case "plus": Plus(g, color); break;
                    case "duplicate": Duplicate(g, color); break;
                    case "front": Stack(g, color, true); break;
                    case "sendback": Stack(g, color, false); break;
                    case "settings": Gear(g, color); break;
                    case "zoomin": Zoom(g, color, true); break;
                    case "zoomout": Zoom(g, color, false); break;
                    case "export": Export(g, color); break;
                    case "close": Cross(g, color); break;
                    case "back": Arrow(g, color, true); break;
                    case "next": Arrow(g, color, false); break;
                    case "check": Check(g, color); break;
                    case "grid": Table(g, color); break;
                    case "spark":
                    case "ai": Spark(g, color); break;
                    case "folder": Folder(g, color); break;
                    case "dot": Dot(g, color); break;
                    case "search": Search(g, color); break;
                    case "refresh": Refresh(g, color); break;
                    case "template": TemplateIcon(g, color); break;
                    case "command": CommandIcon(g, color); break;
                    case "scale": ScaleIcon(g, color); break;
                    case "send": MailIcon(g, color); break;
                    case "note": NoteIcon(g, color); break;
                    case "db": DbIcon(g, color); break;
                    case "pub": PubIcon(g, color); break;
                    default: Dot(g, color); break;
                }
            }
            finally
            {
                g.Restore(state);
            }
        }

        private static void Spark(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                var star = new PointF[] {
                    new PointF(12,1.5f), new PointF(14.4f,9), new PointF(22.5f,12),
                    new PointF(14.4f,15), new PointF(12,22.5f), new PointF(9.6f,15),
                    new PointF(1.5f,12), new PointF(9.6f,9)
                };
                g.DrawPolygon(pen, star);
                using (var p2 = new Pen(Color.FromArgb(120, c), 1.1f))
                {
                    g.DrawLine(p2, 19.5f, 3.5f, 21f, 6f);
                    g.DrawLine(p2, 21f, 6f, 21.5f, 3f);
                }
            }
        }

        private static void Doc(Graphics g, Color c)
        {            using (var pen = new Pen(c, 1.7f))
            {
                var pts = new PointF[] {
                    new PointF(5,3), new PointF(14.5f,3), new PointF(19,7.5f), new PointF(19,21), new PointF(5,21)
                };
                g.DrawLines(pen, pts);
                g.DrawLine(pen, 14.5f, 3, 14.5f, 7.5f);
                g.DrawLine(pen, 14.5f, 7.5f, 19, 7.5f);
                using (var p2 = new Pen(Color.FromArgb(150, c), 1.2f))
                {
                    g.DrawLine(p2, 8, 12, 16, 12);
                    g.DrawLine(p2, 8, 15, 16, 15);
                    g.DrawLine(p2, 8, 18, 13, 18);
                }
            }
        }

        private static void Sheet(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 3, 4, 18, 16);
                g.DrawLine(pen, 3, 9, 21, 9);
                g.DrawLine(pen, 8.5f, 4, 8.5f, 20);
                g.DrawLine(pen, 14.5f, 4, 14.5f, 20);
                g.DrawLine(pen, 3, 14.5f, 21, 14.5f);
            }
        }

        private static void Slide(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 2.5f, 4, 19, 13);
                g.DrawLine(pen, 6, 17.5f, 6, 20.5f);
                g.DrawLine(pen, 18, 17.5f, 18, 20.5f);
                using (var b = new SolidBrush(Color.FromArgb(60, c)))
                    g.FillRectangle(b, 5, 6.5f, 13, 8);
            }
        }

        private static void New(Graphics g, Color c)
        {
            Doc(g, c);
            using (var pen = new Pen(c, 1.7f))
            {
                g.DrawLine(pen, 17, 15, 17, 22);
                g.DrawLine(pen, 13.5f, 18.5f, 20.5f, 18.5f);
            }
        }

        private static void Open(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawLine(pen, 3, 7, 10, 7);
                g.DrawLine(pen, 3, 7, 3, 19);
                g.DrawLine(pen, 3, 19, 21, 19);
                g.DrawLine(pen, 21, 19, 21, 10);
                g.DrawLine(pen, 21, 10, 8, 10);
                g.DrawLine(pen, 8, 10, 5.5f, 19);
            }
            using (var b = new SolidBrush(Color.FromArgb(40, c)))
                g.FillPolygon(b, new PointF[] { new PointF(5.5f, 11), new PointF(21, 11), new PointF(21, 18.5f), new PointF(5.5f, 18.5f) });
        }

        private static void Save(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 4, 3.5f, 16, 17);
                g.DrawRectangle(pen, 8, 12, 8, 8.5f);
                g.DrawRectangle(pen, 7.5f, 4.5f, 9, 5);
            }
        }

        private static void Undo(Graphics g, Color c, bool redo)
        {
            using (var pen = new Pen(c, 1.7f))
            {
                if (redo)
                {
                    g.DrawArc(pen, 4, 8, 16, 12, 200, 200);
                    g.DrawLine(pen, 20, 8.5f, 20, 13);
                    g.DrawLine(pen, 20, 8.5f, 15.5f, 8.5f);
                }
                else
                {
                    g.DrawArc(pen, 4, 8, 16, 12, -40, 200);
                    g.DrawLine(pen, 4, 8.5f, 4, 13);
                    g.DrawLine(pen, 4, 8.5f, 8.5f, 8.5f);
                }
            }
        }

        private static void SortIcon(Graphics g, Color c, bool ascending)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawLine(pen, 3, 6, 12, 6);
                g.DrawLine(pen, 3, 11, 10, 11);
                g.DrawLine(pen, 3, 16, 8, 16);
                float y = ascending ? 19 : 5;
                float tip = ascending ? 5 : 19;
                float head = ascending ? tip + 3 : tip - 3;
                g.DrawLine(pen, 17, y, 17, tip);
                g.DrawLine(pen, 14, head, 17, tip);
                g.DrawLine(pen, 20, head, 17, tip);
            }
        }

        private static void Glyph(Graphics g, string s, Color c, FontStyle style, float size)
        {
            using (var f = new Font("Segoe UI", size, style, GraphicsUnit.Point))
            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            using (var b = new SolidBrush(c))
            {
                var r = new RectangleF(0, 0, 24, 24);
                g.DrawString(s, f, b, r, fmt);
            }
        }

        private static void Underline(Graphics g, Color c)
        {
            using (var f = new Font("Segoe UI", 13, FontStyle.Bold, GraphicsUnit.Point))
            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            using (var b = new SolidBrush(c))
                g.DrawString("U", f, b, new RectangleF(0, -2, 24, 24), fmt);
            using (var pen = new Pen(c, 2.4f)) g.DrawLine(pen, 5, 21, 19, 21);
        }

        private static void Align(Graphics g, Color c, int mode)
        {
            using (var pen = new Pen(c, 1.7f))
            {
                float[] w = { 18, 12, 18, 9 };
                for (int i = 0; i < 4; i++)
                {
                    float y = 5 + i * 4.6f;
                    float x = mode == 0 ? 3 : (mode == 1 ? 12 - w[i] / 2 : 21 - w[i]);
                    g.DrawLine(pen, x, y, x + w[i], y);
                }
            }
        }

        private static void Bullet(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.7f))
            using (var b = new SolidBrush(c))
            {
                for (int i = 0; i < 3; i++)
                {
                    float y = 6 + i * 6;
                    g.FillRectangle(b, 3, y - 1.5f, 3, 3);
                    g.DrawLine(pen, 9, y, 21, y);
                }
            }
        }

        private static void ColorIcon(Graphics g, Color c)
        {
            Glyph(g, "A", c, FontStyle.Bold, 13);
            using (var b = new SolidBrush(c)) g.FillRectangle(b, 4, 19.5f, 16, 3.2f);
        }

        private static void Fill(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 5, 9, 10, 9);
                g.DrawLine(pen, 5, 13.5f, 15, 13.5f);
                g.DrawLine(pen, 9, 5, 13, 2);
                g.DrawLine(pen, 15, 4, 20, 9);
            }
            using (var b = new SolidBrush(Color.FromArgb(70, c)))
                g.FillRectangle(b, 10, 14, 5, 4);
        }

        private static void Table(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.5f))
            {
                g.DrawRectangle(pen, 3, 4, 18, 16);
                for (int i = 1; i < 3; i++) g.DrawLine(pen, 3, 4 + i * 5.3f, 21, 4 + i * 5.3f);
                for (int i = 1; i < 3; i++) g.DrawLine(pen, 3 + i * 6, 4, 3 + i * 6, 20);
            }
        }

        private static void InsertRow(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.4f))
            {
                g.DrawRectangle(pen, 2, 3, 13, 10);
                g.DrawLine(pen, 2, 8, 15, 8);
            }
            using (var pen = new Pen(c, 1.8f))
            {
                g.DrawLine(pen, 19, 14, 19, 21);
                g.DrawLine(pen, 15.5f, 17.5f, 22.5f, 17.5f);
            }
        }

        private static void InsertCol(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.4f))
            {
                g.DrawRectangle(pen, 3, 2, 10, 13);
                g.DrawLine(pen, 8, 2, 8, 15);
            }
            using (var pen = new Pen(c, 1.8f))
            {
                g.DrawLine(pen, 18, 14, 18, 21);
                g.DrawLine(pen, 14.5f, 17.5f, 21.5f, 17.5f);
            }
        }

        private static void DelRow(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.4f))
            {
                g.DrawRectangle(pen, 2, 3, 13, 10);
                g.DrawLine(pen, 2, 8, 15, 8);
            }
            using (var pen = new Pen(c, 1.7f))
            {
                g.DrawLine(pen, 16, 17, 22, 20);
                g.DrawLine(pen, 22, 17, 16, 20);
            }
        }

        private static void DelCol(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.4f))
            {
                g.DrawRectangle(pen, 3, 2, 10, 13);
                g.DrawLine(pen, 8, 2, 8, 15);
            }
            using (var pen = new Pen(c, 1.7f))
            {
                g.DrawLine(pen, 16, 17, 22, 20);
                g.DrawLine(pen, 22, 17, 16, 20);
            }
        }

        private static void Trash(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 6, 7, 12, 14);
                g.DrawLine(pen, 4, 7, 20, 7);
                g.DrawLine(pen, 9, 4, 15, 4);
                g.DrawLine(pen, 8.5f, 10, 8.5f, 18);
                g.DrawLine(pen, 12, 10, 12, 18);
                g.DrawLine(pen, 15.5f, 10, 15.5f, 18);
            }
        }

        private static void Rect(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.8f)) g.DrawRectangle(pen, 4, 6, 16, 12);
        }

        private static void Ellipse(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.8f)) g.DrawEllipse(pen, 4, 6, 16, 12);
        }

        private static void Image(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.8f)) g.DrawRectangle(pen, 3, 5, 18, 14);
            using (var b = new SolidBrush(c))
            {
                g.FillEllipse(b, 14, 8, 4, 4);
                var pts = new[] { new PointF(5, 17), new PointF(10, 11), new PointF(14, 15), new PointF(17, 13), new PointF(20, 17) };
                g.FillPolygon(b, pts);
            }
        }

        private static void Play(Graphics g, Color c)
        {
            using (var b = new SolidBrush(c))
                g.FillPolygon(b, new PointF[] { new PointF(8, 5), new PointF(20, 12), new PointF(8, 19) });
        }

        private static void Plus(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.8f))
            {
                g.DrawLine(pen, 12, 4, 12, 20);
                g.DrawLine(pen, 4, 12, 20, 12);
            }
        }

        private static void Duplicate(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.5f))
            {
                g.DrawRectangle(pen, 3, 8, 13, 13);
                g.DrawRectangle(pen, 8, 3, 13, 13);
            }
        }

        private static void Stack(Graphics g, Color c, bool front)
        {
            using (var pen = new Pen(c, 1.5f))
            {
                g.DrawRectangle(pen, 3, 3, 12, 12);
                g.DrawRectangle(pen, 9, 9, 12, 12);
            }
            using (var pen = new Pen(c, 1.6f))
            {
                if (front) { g.DrawLine(pen, 15, 3, 15, 7); g.DrawLine(pen, 13, 5, 17, 5); }
                else { g.DrawLine(pen, 9, 21, 9, 17); g.DrawLine(pen, 7, 19, 11, 19); }
            }
        }

        private static void Gear(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawEllipse(pen, 8, 8, 8, 8);
                for (int i = 0; i < 8; i++)
                {
                    double a = i * Math.PI / 4;
                    float x1 = (float)(12 + Math.Cos(a) * 7.5);
                    float y1 = (float)(12 + Math.Sin(a) * 7.5);
                    float x2 = (float)(12 + Math.Cos(a) * 10);
                    float y2 = (float)(12 + Math.Sin(a) * 10);
                    g.DrawLine(pen, x1, y1, x2, y2);
                }
            }
        }

        private static void Zoom(Graphics g, Color c, bool plus)
        {
            using (var pen = new Pen(c, 1.7f))
            {
                g.DrawEllipse(pen, 3, 3, 13, 13);
                g.DrawLine(pen, 15, 15, 21, 21);
                g.DrawLine(pen, 6.5f, 9.5f, 12.5f, 9.5f);
                if (plus) g.DrawLine(pen, 9.5f, 6.5f, 9.5f, 12.5f);
            }
        }

        private static void Export(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawLine(pen, 4, 14, 4, 20);
                g.DrawLine(pen, 4, 20, 20, 20);
                g.DrawLine(pen, 20, 20, 20, 14);
                g.DrawLine(pen, 12, 3, 12, 15);
                g.DrawLine(pen, 7.5f, 7.5f, 12, 3);
                g.DrawLine(pen, 16.5f, 7.5f, 12, 3);
            }
        }

        private static void Cross(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawLine(pen, 6, 6, 18, 18);
                g.DrawLine(pen, 18, 6, 6, 18);
            }
        }

        private static void Arrow(Graphics g, Color c, bool left)
        {
            using (var pen = new Pen(c, 1.8f))
            {
                if (left)
                {
                    g.DrawLine(pen, 19, 12, 5, 12);
                    g.DrawLine(pen, 11, 6, 5, 12);
                    g.DrawLine(pen, 11, 18, 5, 12);
                }
                else
                {
                    g.DrawLine(pen, 5, 12, 19, 12);
                    g.DrawLine(pen, 13, 6, 19, 12);
                    g.DrawLine(pen, 13, 18, 19, 12);
                }
            }
        }

        private static void Check(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 2f))
            {
                g.DrawLine(pen, 5, 12, 10, 17);
                g.DrawLine(pen, 10, 17, 19, 7);
            }
        }

        private static void Folder(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 3, 6, 18, 13);
                g.DrawLine(pen, 3, 9, 21, 9);
            }
        }

        private static void Search(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.7f))
            {
                g.DrawEllipse(pen, 4, 4, 12, 12);
                g.DrawLine(pen, 14.5f, 14.5f, 20, 20);
            }
        }

        private static void Refresh(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.7f))
            {
                g.DrawArc(pen, 4, 4, 16, 16, 35, 285);
                g.DrawLine(pen, 17, 3, 19, 7);
                g.DrawLine(pen, 19, 7, 14.5f, 7);
            }
        }

        private static void TemplateIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.5f))
            {
                g.DrawRectangle(pen, 3, 4, 18, 16);
                g.DrawLine(pen, 3, 9, 21, 9);
                g.DrawLine(pen, 9, 9, 9, 20);
                g.DrawLine(pen, 14, 12, 19, 12);
                g.DrawLine(pen, 14, 16, 19, 16);
            }
        }

        private static void CommandIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 3, 3, 18, 18);
                g.DrawLine(pen, 7, 9, 17, 9);
                g.DrawLine(pen, 7, 13, 17, 13);
                g.DrawLine(pen, 7, 17, 13, 17);
            }
        }

        private static void ScaleIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 4, 7, 16, 12);
                g.DrawLine(pen, 4, 7, 8, 3);
                g.DrawLine(pen, 20, 7, 16, 3);
                g.DrawLine(pen, 7, 18, 12, 13);
                g.DrawLine(pen, 12, 13, 17, 18);
                g.DrawLine(pen, 12, 13, 12, 17);
            }
        }

        private static void MailIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 3, 5, 18, 14);
                g.DrawLine(pen, 3, 5, 12, 13);
                g.DrawLine(pen, 21, 5, 12, 13);
            }
        }

        private static void NoteIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                g.DrawRectangle(pen, 5, 3, 14, 18);
                g.DrawLine(pen, 8, 8, 16, 8);
                g.DrawLine(pen, 8, 12, 16, 12);
                g.DrawLine(pen, 8, 16, 13, 16);
                g.DrawLine(pen, 19, 3, 19, 8);
            }
        }

        private static void DbIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.5f))
            {
                g.DrawEllipse(pen, 4, 3, 16, 5);
                g.DrawLine(pen, 4, 5.5f, 4, 19);
                g.DrawLine(pen, 20, 5.5f, 20, 19);
                g.DrawArc(pen, 4, 16, 16, 5, 0, 180);
                g.DrawArc(pen, 4, 10, 16, 5, 0, 180);
            }
        }

        private static void PubIcon(Graphics g, Color c)
        {
            using (var pen = new Pen(c, 1.5f))
            {
                g.DrawRectangle(pen, 4, 3, 16, 18);
                g.DrawRectangle(pen, 7, 7, 6, 5);
                g.DrawLine(pen, 7, 15, 17, 15);
                g.DrawLine(pen, 7, 18, 14, 18);
            }
        }

        private static void Dot(Graphics g, Color c)
        {
            using (var b = new SolidBrush(c)) g.FillEllipse(b, 9, 9, 6, 6);
        }
    }
}

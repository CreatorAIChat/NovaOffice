using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Text;
using System.Xml;

namespace NovaOffice.Publishing
{
    public class PubElement
    {
        public int Kind; // 0 text, 1 rect, 2 image
        public float X, Y, W, H;
        public string Text = "";
        public float FontSize = 18f;
        public bool Bold;
        public bool Italic;
        public int ColorArgb = unchecked((int)0xFF1F2430);
        public int FillArgb = unchecked((int)0xFFE8F0FE);
        public int LineArgb = unchecked((int)0xFF2F6FED);
        public bool HasFill = true;
        public string ImageBase64 = "";
        public Image Image;

        public PubElement Clone()
        {
            var e = (PubElement)MemberwiseClone();
            e.Image = Image;
            return e;
        }
    }

    public class PubPage
    {
        public float Width = 794f, Height = 1123f;
        public int BackgroundArgb = unchecked((int)0xFFFFFFFF);
        public readonly List<PubElement> Elements = new List<PubElement>();

        public PubPage Clone()
        {
            var p = new PubPage { Width = Width, Height = Height, BackgroundArgb = BackgroundArgb };
            foreach (var e in Elements) p.Elements.Add(e.Clone());
            return p;
        }
    }

    public class PubDocument
    {
        public string Title = "未命名出版物";
        public readonly List<PubPage> Pages = new List<PubPage>();

        public static PubDocument CreateBlank()
        {
            var d = new PubDocument();
            var p = new PubPage();
            var title = new PubElement { Kind = 0, X = 64, Y = 70, W = 666, H = 70, Text = "NOVA 出版物", FontSize = 40f, Bold = true };
            p.Elements.Add(title);
            var sub = new PubElement { Kind = 0, X = 64, Y = 146, W = 666, H = 34, Text = "双击文字即可编辑；拖动可移动，右下角手柄可缩放。", FontSize = 15f, ColorArgb = unchecked((int)0xFF6B7280) };
            p.Elements.Add(sub);
            var band = new PubElement { Kind = 1, X = 64, Y = 200, W = 666, H = 8, FillArgb = unchecked((int)0xFF2F6FED), LineArgb = unchecked((int)0xFF2F6FED), HasFill = true };
            p.Elements.Add(band);
            d.Pages.Add(p);
            return d;
        }

        public string ToXml()
        {
            var sb = new StringBuilder();
            var settings = new XmlWriterSettings { Indent = true, Encoding = new UTF8Encoding(false) };
            using (var w = XmlWriter.Create(sb, settings))
            {
                w.WriteStartDocument();
                w.WriteStartElement("nova-publication");
                w.WriteAttributeString("version", "1");
                w.WriteAttributeString("title", Title ?? "");
                foreach (var p in Pages)
                {
                    w.WriteStartElement("page");
                    w.WriteAttributeString("width", p.Width.ToString("0.##"));
                    w.WriteAttributeString("height", p.Height.ToString("0.##"));
                    w.WriteAttributeString("background", p.BackgroundArgb.ToString());
                    foreach (var e in p.Elements)
                    {
                        w.WriteStartElement("element");
                        w.WriteAttributeString("kind", e.Kind.ToString());
                        w.WriteAttributeString("x", e.X.ToString("0.##"));
                        w.WriteAttributeString("y", e.Y.ToString("0.##"));
                        w.WriteAttributeString("w", e.W.ToString("0.##"));
                        w.WriteAttributeString("h", e.H.ToString("0.##"));
                        w.WriteAttributeString("font", e.FontSize.ToString("0.##"));
                        w.WriteAttributeString("bold", e.Bold ? "1" : "0");
                        w.WriteAttributeString("italic", e.Italic ? "1" : "0");
                        w.WriteAttributeString("color", e.ColorArgb.ToString());
                        w.WriteAttributeString("fill", e.FillArgb.ToString());
                        w.WriteAttributeString("line", e.LineArgb.ToString());
                        w.WriteAttributeString("hasfill", e.HasFill ? "1" : "0");
                        if (!string.IsNullOrEmpty(e.ImageBase64)) w.WriteAttributeString("image", e.ImageBase64);
                        w.WriteElementString("text", e.Text ?? "");
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
            return sb.ToString();
        }

        public static PubDocument FromXml(string xml)
        {
            var d = new PubDocument();
            var doc = new XmlDocument();
            doc.LoadXml(xml);
            var root = doc.DocumentElement;
            if (root == null) return CreateBlank();
            if (root.HasAttribute("title")) d.Title = root.GetAttribute("title");
            foreach (XmlNode pn in root.SelectNodes("page"))
            {
                var p = new PubPage();
                p.Width = Float(pn, "width", 794f);
                p.Height = Float(pn, "height", 1123f);
                p.BackgroundArgb = Int(pn, "background", unchecked((int)0xFFFFFFFF));
                foreach (XmlNode en in pn.SelectNodes("element"))
                {
                    var e = new PubElement();
                    e.Kind = Int(en, "kind", 0);
                    e.X = Float(en, "x", 0f); e.Y = Float(en, "y", 0f);
                    e.W = Float(en, "w", 100f); e.H = Float(en, "h", 40f);
                    e.FontSize = Float(en, "font", 18f);
                    e.Bold = Int(en, "bold", 0) == 1;
                    e.Italic = Int(en, "italic", 0) == 1;
                    e.ColorArgb = Int(en, "color", unchecked((int)0xFF1F2430));
                    e.FillArgb = Int(en, "fill", unchecked((int)0xFFE8F0FE));
                    e.LineArgb = Int(en, "line", unchecked((int)0xFF2F6FED));
                    e.HasFill = Int(en, "hasfill", 1) == 1;
                    if (en.Attributes != null && en.Attributes["image"] != null) e.ImageBase64 = en.Attributes["image"].Value;
                    var tn = en.SelectSingleNode("text");
                    e.Text = tn != null ? tn.InnerText : "";
                    if (!string.IsNullOrEmpty(e.ImageBase64))
                    {
                        try { e.Image = Image.FromStream(new MemoryStream(Convert.FromBase64String(e.ImageBase64))); }
                        catch { e.Image = null; }
                    }
                    p.Elements.Add(e);
                }
                d.Pages.Add(p);
            }
            if (d.Pages.Count == 0) d.Pages.Add(new PubPage());
            return d;
        }

        private static float Float(XmlNode n, string key, float def)
        {
            if (n.Attributes == null || n.Attributes[key] == null) return def;
            float f;
            return float.TryParse(n.Attributes[key].Value, out f) ? f : def;
        }

        private static int Int(XmlNode n, string key, int def)
        {
            if (n.Attributes == null || n.Attributes[key] == null) return def;
            int i;
            return int.TryParse(n.Attributes[key].Value, out i) ? i : def;
        }

        public static void Save(PubDocument d, string path)
        {
            File.WriteAllText(path, d.ToXml(), new UTF8Encoding(false));
        }

        public static PubDocument Load(string path)
        {
            return FromXml(File.ReadAllText(path, Encoding.UTF8));
        }
    }

    /// <summary>页面渲染器，画布与打印/PDF 共用。</summary>
    public static class PubRenderer
    {
        public static void Draw(Graphics g, PubPage page, float scale)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.FillRectangle(new SolidBrush(Color.FromArgb(page.BackgroundArgb)), 0, 0, page.Width * scale, page.Height * scale);
            foreach (var e in page.Elements) DrawElement(g, e, scale);
        }

        public static void DrawElement(Graphics g, PubElement e, float scale)
        {
            var r = new RectangleF(e.X * scale, e.Y * scale, Math.Max(2, e.W * scale), Math.Max(2, e.H * scale));
            if (e.Kind == 1)
            {
                if (e.HasFill) g.FillRectangle(new SolidBrush(Color.FromArgb(e.FillArgb)), r);
                g.DrawRectangle(new Pen(Color.FromArgb(e.LineArgb), Math.Max(1f, 1.2f * scale)), r.X, r.Y, r.Width, r.Height);
            }
            else if (e.Kind == 2 && e.Image != null)
            {
                g.DrawImage(e.Image, r);
                g.DrawRectangle(new Pen(Color.FromArgb(unchecked((int)0xFFD5DAE1)), 1f), r.X, r.Y, r.Width, r.Height);
            }
            else
            {
                float fs = Math.Max(4f, e.FontSize * scale);
                var style = FontStyle.Regular;
                if (e.Bold) style |= FontStyle.Bold;
                if (e.Italic) style |= FontStyle.Italic;
                using (var font = new Font("Microsoft YaHei", fs, style, GraphicsUnit.Pixel))
                using (var brush = new SolidBrush(Color.FromArgb(e.ColorArgb)))
                {
                    var fmt = new StringFormat { Trimming = StringTrimming.Word, FormatFlags = StringFormatFlags.LineLimit };
                    g.DrawString(e.Text ?? "", font, brush, r, fmt);
                }
            }
        }

        public static Bitmap RenderPage(PubPage page, float scale)
        {
            int w = Math.Max(1, (int)Math.Round(page.Width * scale));
            int h = Math.Max(1, (int)Math.Round(page.Height * scale));
            var bmp = new Bitmap(w, h);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                Draw(g, page, scale);
            }
            return bmp;
        }
    }
}

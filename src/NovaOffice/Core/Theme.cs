using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace NovaOffice.Core
{
    /// <summary>全局视觉规范：灰白纸面 + 纯黑结构色 + 薄荷色强调。</summary>
    public static class Theme
    {
        public static readonly Color Ink = Color.FromArgb(9, 10, 12);
        public static readonly Color Ink2 = Color.FromArgb(22, 24, 29);
        public static readonly Color Ink3 = Color.FromArgb(36, 39, 46);
        public static readonly Color Paper = Color.FromArgb(244, 245, 247);
        public static readonly Color Panel = Color.FromArgb(252, 253, 254);
        public static readonly Color Line = Color.FromArgb(226, 229, 234);
        public static readonly Color Line2 = Color.FromArgb(208, 212, 219);
        public static readonly Color Text = Color.FromArgb(24, 26, 30);
        public static readonly Color Muted = Color.FromArgb(136, 142, 151);
        public static readonly Color Accent = Color.FromArgb(0, 208, 156);
        public static readonly Color AccentDark = Color.FromArgb(0, 168, 126);
        public static readonly Color AccentSoft = Color.FromArgb(231, 250, 244);
        public static readonly Color Blue = Color.FromArgb(74, 134, 255);
        public static readonly Color Warn = Color.FromArgb(226, 74, 80);
        public static readonly Color Hover = Color.FromArgb(240, 242, 245);
        public static readonly Color Sel = Color.FromArgb(210, 214, 222);
        public static readonly Color Stage = Color.FromArgb(229, 232, 237);
        public static readonly Color Amber = Color.FromArgb(255, 186, 66);

        private static readonly Dictionary<string, Font> Fonts = new Dictionary<string, Font>();
        public static string UiFamily = "Microsoft YaHei UI";
        public static string NumFamily = "Segoe UI";

        static Theme()
        {
            try
            {
                using (var col = new InstalledFontCollection())
                {
                    bool hasUi = false, hasNum = false;
                    foreach (var f in col.Families)
                    {
                        if (string.Equals(f.Name, "Microsoft YaHei UI", StringComparison.OrdinalIgnoreCase)) hasUi = true;
                        if (string.Equals(f.Name, "Segoe UI", StringComparison.OrdinalIgnoreCase)) hasNum = true;
                    }
                    if (!hasUi) UiFamily = "Microsoft YaHei";
                    if (!hasNum) NumFamily = UiFamily;
                }
            }
            catch { }
        }

        /// <summary>按界面语言切换 UI 字体，保证日文/韩文/阿拉伯文/西里尔字母都能正常显示。</summary>
        public static void SetUiLanguage(string code)
        {
            string family;
            if (string.Equals(code, "ja-JP", StringComparison.OrdinalIgnoreCase)) family = "Yu Gothic UI";
            else if (string.Equals(code, "ko-KR", StringComparison.OrdinalIgnoreCase)) family = "Malgun Gothic";
            else if (code != null && code.StartsWith("zh", StringComparison.OrdinalIgnoreCase)) family = "Microsoft YaHei UI";
            else family = "Segoe UI";

            if (!HasFamily(family))
                family = HasFamily("Microsoft YaHei UI") ? "Microsoft YaHei UI" : "Segoe UI";
            UiFamily = family;
            NumFamily = "Segoe UI";
        }

        private static bool HasFamily(string name)
        {
            try
            {
                using (var col = new InstalledFontCollection())
                {
                    foreach (var f in col.Families)
                        if (string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase)) return true;
                }
            }
            catch { }
            return false;
        }

        public static Font F(float pt, FontStyle style = FontStyle.Regular)
        {
            string key = pt.ToString("0.#") + "|" + (int)style + "|" + UiFamily;
            if (!Fonts.ContainsKey(key))
            {
                Fonts[key] = new Font(UiFamily, pt, style, GraphicsUnit.Point);
            }
            return Fonts[key];
        }

        public static Font N(float pt, FontStyle style = FontStyle.Regular)
        {
            string key = "n" + pt.ToString("0.#") + "|" + (int)style + "|" + NumFamily;
            if (!Fonts.ContainsKey(key))
            {
                Fonts[key] = new Font(NumFamily, pt, style, GraphicsUnit.Point);
            }
            return Fonts[key];
        }

        public static string Hex(Color c)
        {
            return c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");
        }

        public static Color FromHex(string s, Color fallback)
        {
            if (string.IsNullOrWhiteSpace(s)) return fallback;
            s = s.Trim().TrimStart('#');
            try
            {
                if (s.Length == 6)
                    return Color.FromArgb(Convert.ToInt32(s.Substring(0, 2), 16), Convert.ToInt32(s.Substring(2, 2), 16), Convert.ToInt32(s.Substring(4, 2), 16));
                if (s.Length == 8)
                    return Color.FromArgb(Convert.ToInt32(s.Substring(0, 2), 16), Convert.ToInt32(s.Substring(2, 2), 16), Convert.ToInt32(s.Substring(4, 2), 16), Convert.ToInt32(s.Substring(6, 2), 16));
            }
            catch { }
            return fallback;
        }

        public static Color Alpha(Color c, int a)
        {
            return Color.FromArgb(Math.Max(0, Math.Min(255, a)), c.R, c.G, c.B);
        }

        public static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            var p = new GraphicsPath();
            float rr = Math.Min(radius, Math.Min(r.Width, r.Height) / 2f);
            if (rr <= 0.1f)
            {
                p.AddRectangle(r);
                return p;
            }
            p.AddArc(r.X, r.Y, rr * 2, rr * 2, 180, 90);
            p.AddArc(r.Right - rr * 2, r.Y, rr * 2, rr * 2, 270, 90);
            p.AddArc(r.Right - rr * 2, r.Bottom - rr * 2, rr * 2, rr * 2, 0, 90);
            p.AddArc(r.X, r.Bottom - rr * 2, rr * 2, rr * 2, 90, 90);
            p.CloseFigure();
            return p;
        }

        public static void FillRound(Graphics g, RectangleF r, float radius, Color color)
        {
            using (var p = RoundRect(r, radius))
            using (var b = new SolidBrush(color)) g.FillPath(b, p);
        }

        public static void FillRound(Graphics g, Rectangle r, int radius, Color color)
        {
            FillRound(g, new RectangleF(r.X, r.Y, r.Width, r.Height), radius, color);
        }

        public static void DrawRound(Graphics g, RectangleF r, float radius, Color color, float width = 1f)
        {
            using (var p = RoundRect(r, radius))
            using (var pen = new Pen(color, width)) g.DrawPath(pen, p);
        }

        public static void Shadow(Graphics g, RectangleF r, int radius, int spread = 10, int maxAlpha = 42)
        {
            for (int i = spread; i >= 1; i--)
            {
                int a = (int)(maxAlpha * (1 - (double)i / (spread + 1)));
                var rr = new RectangleF(r.X - i, r.Y - i + 2, r.Width + i * 2, r.Height + i * 2);
                FillRound(g, rr, radius + i, Color.FromArgb(Math.Max(2, a / 3), 8, 10, 12));
            }
            FillRound(g, r, radius, Color.FromArgb(30, 8, 10, 12));
        }

        public static void HLine(Graphics g, float x1, float y, float x2, Color c)
        {
            using (var pen = new Pen(c, 1)) g.DrawLine(pen, x1, y, x2, y);
        }

        public static void UiText(Graphics g, string text, Font f, Color c, Rectangle r, TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter)
        {
            TextRenderer.DrawText(g, text, f, r, c, flags | TextFormatFlags.NoPadding);
        }

        public static void UiText(Graphics g, string text, Font f, Color c, int x, int y, int w, int h, TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter)
        {
            UiText(g, text, f, c, new Rectangle(x, y, w, h), flags);
        }

        public static int Measure(Graphics g, string text, Font f)
        {
            return TextRenderer.MeasureText(g, text, f, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding).Width;
        }

        public static string Ellipsis(Graphics g, string text, Font f, int maxWidth)
        {
            if (string.IsNullOrEmpty(text)) return "";
            if (Measure(g, text, f) <= maxWidth) return text;
            string s = text;
            while (s.Length > 1 && Measure(g, s + "…", f) > maxWidth) s = s.Substring(0, s.Length - 1);
            return s + "…";
        }
    }
}

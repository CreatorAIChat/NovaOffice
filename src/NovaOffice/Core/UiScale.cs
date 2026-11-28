using System;
using System.Drawing;
using System.Globalization;
using System.IO;

namespace NovaOffice.Core
{
    /// <summary>
    /// 仅作用于“应用界面”的运行期缩放，不影响文档内容本身的字号与排版。
    /// 100% / 110% / 125% / 150%，持久化到 %APPDATA%\NovaOffice\ui-scale.txt。
    /// </summary>
    public static class UiScale
    {
        public const float Min = 0.90f;
        public const float Max = 1.50f;

        private static float _factor;

        static UiScale()
        {
            _factor = 1f;
            try
            {
                string p = StorePath;
                if (File.Exists(p))
                {
                    float f = float.Parse(File.ReadAllText(p).Trim(), CultureInfo.InvariantCulture);
                    if (f >= Min && f <= Max) _factor = f;
                }
            }
            catch { }
        }

        public static float Factor { get { return _factor; } }

        public static int Percent { get { return (int)Math.Round(_factor * 100); } }

        private static string StorePath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return Path.Combine(dir, "ui-scale.txt");
            }
        }

        public static void Set(float factor)
        {
            float f = Math.Max(Min, Math.Min(Max, factor));
            f = (float)Math.Round(f * 100f) / 100f;
            if (Math.Abs(f - _factor) < 0.001f) return;
            _factor = f;
            try { File.WriteAllText(StorePath, f.ToString("0.##", CultureInfo.InvariantCulture)); } catch { }
        }

        public static void Nudge(int deltaPercent)
        {
            Set(_factor + deltaPercent / 100f);
        }

        public static int I(float value)
        {
            return (int)Math.Round(value * _factor);
        }

        public static float F(float value)
        {
            return value * _factor;
        }

        public static Font UiFont(float point, FontStyle style = FontStyle.Regular)
        {
            return Theme.F(point * _factor, style);
        }

        public static Font NumFont(float point, FontStyle style = FontStyle.Regular)
        {
            return Theme.N(point * _factor, style);
        }

        public static Rectangle Rect(int x, int y, int w, int h)
        {
            return new Rectangle(I(x), I(y), I(w), I(h));
        }
    }
}


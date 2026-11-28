using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace NovaOffice.Slide
{
    /// <summary>PPT 图片效果参数。数值范围：亮度/对比度 -100..100，透明度 0..100。</summary>
    public class ImageEffectSettings
    {
        public int Brightness;
        public int Contrast;
        public int Transparency;
        public bool Grayscale;
        public int BorderWidth;
        public Color BorderColor = Color.White;
        public bool Shadow;

        public ImageEffectSettings Clone()
        {
            return new ImageEffectSettings
            {
                Brightness = Brightness, Contrast = Contrast, Transparency = Transparency,
                Grayscale = Grayscale, BorderWidth = BorderWidth, BorderColor = BorderColor, Shadow = Shadow
            };
        }

        public bool IsPixelDefault
        {
            get { return Brightness == 0 && Contrast == 0 && Transparency == 0 && !Grayscale; }
        }

        public bool IsDefault
        {
            get { return IsPixelDefault && BorderWidth <= 0 && !Shadow; }
        }

        public string PixelKey
        {
            get { return Brightness + "|" + Contrast + "|" + Transparency + "|" + (Grayscale ? 1 : 0); }
        }

        public void Normalize()
        {
            Brightness = Math.Max(-100, Math.Min(100, Brightness));
            Contrast = Math.Max(-100, Math.Min(100, Contrast));
            Transparency = Math.Max(0, Math.Min(100, Transparency));
            BorderWidth = Math.Max(0, Math.Min(12, BorderWidth));
        }

        public static ImageEffectSettings From(ShEle e)
        {
            return new ImageEffectSettings
            {
                Brightness = e.Brightness, Contrast = e.Contrast, Transparency = e.Transparency,
                Grayscale = e.Grayscale, BorderWidth = e.BorderWidth, BorderColor = e.BorderColor, Shadow = e.Shadow
            };
        }

        public void CopyTo(ShEle e)
        {
            Normalize();
            e.Brightness = Brightness;
            e.Contrast = Contrast;
            e.Transparency = Transparency;
            e.Grayscale = Grayscale;
            e.BorderWidth = BorderWidth;
            e.BorderColor = BorderColor;
            e.Shadow = Shadow;
        }
    }

    /// <summary>图片像素效果：亮度、对比度、透明度、灰度。使用 ColorMatrix，不逐像素改写。</summary>
    public static class ImageEffects
    {
        public static bool HasPixelEffects(int brightness, int contrast, int transparency, bool grayscale)
        {
            return brightness != 0 || contrast != 0 || transparency != 0 || grayscale;
        }

        /// <summary>无像素效果时返回原图（不拥有）；有效果时返回新建位图（调用方拥有）。</summary>
        public static Image Apply(Image src, int brightness, int contrast, int transparency, bool grayscale)
        {
            if (src == null) return null;
            brightness = Math.Max(-100, Math.Min(100, brightness));
            contrast = Math.Max(-100, Math.Min(100, contrast));
            transparency = Math.Max(0, Math.Min(100, transparency));
            if (!HasPixelEffects(brightness, contrast, transparency, grayscale)) return src;

            float b = brightness / 100f;
            float c = 1f + contrast / 100f;
            if (c < 0f) c = 0f;
            float a = 1f - transparency / 100f;
            int boff = (int)Math.Round(b * 127f);

            var dst = new Bitmap(Math.Max(1, src.Width), Math.Max(1, src.Height), PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(dst))
            {
                g.Clear(Color.Transparent);
                g.CompositingMode = CompositingMode.SourceOver;
                g.InterpolationMode = InterpolationMode.NearestNeighbor;
                g.DrawImage(src, new Rectangle(0, 0, dst.Width, dst.Height),
                    0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
            }

            var rect = new Rectangle(0, 0, dst.Width, dst.Height);
            var bits = dst.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                int stride = Math.Abs(bits.Stride);
                int bytes = stride * dst.Height;
                var buf = new byte[bytes];
                System.Runtime.InteropServices.Marshal.Copy(bits.Scan0, buf, 0, bytes);
                for (int i = 0; i < bytes; i += 4)
                {
                    int bb = buf[i], gg = buf[i + 1], rr = buf[i + 2], aa = buf[i + 3];
                    if (grayscale)
                    {
                        int y = (rr * 299 + gg * 587 + bb * 114) / 1000;
                        int v = Clamp((int)Math.Round((y - 128) * c + 128 + boff));
                        buf[i] = buf[i + 1] = buf[i + 2] = (byte)v;
                    }
                    else
                    {
                        buf[i] = (byte)Clamp((int)Math.Round((bb - 128) * c + 128 + boff));
                        buf[i + 1] = (byte)Clamp((int)Math.Round((gg - 128) * c + 128 + boff));
                        buf[i + 2] = (byte)Clamp((int)Math.Round((rr - 128) * c + 128 + boff));
                    }
                    if (transparency > 0) buf[i + 3] = (byte)Clamp((int)Math.Round(aa * a));
                }
                System.Runtime.InteropServices.Marshal.Copy(buf, 0, bits.Scan0, bytes);
            }
            finally { dst.UnlockBits(bits); }
            return dst;
        }

        private static int Clamp(int v)
        {
            return v < 0 ? 0 : (v > 255 ? 255 : v);
        }

        public static Bitmap FitForPreview(Image src, int maxW, int maxH)
        {
            if (src == null) return new Bitmap(1, 1);
            float k = Math.Min(1f, Math.Min(maxW / (float)src.Width, maxH / (float)src.Height));
            int w = Math.Max(1, (int)Math.Round(src.Width * k));
            int h = Math.Max(1, (int)Math.Round(src.Height * k));
            var dst = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(dst))
            {
                g.Clear(Color.White);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.DrawImage(src, 0, 0, w, h);
            }
            return dst;
        }
    }
}

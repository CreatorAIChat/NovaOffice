using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using NovaOffice.Slide;

namespace NovaOffice.Probe
{
    public static class M27Probe
    {
        private static int _fail;
        private static readonly List<string> _log = new List<string>();

        private static void Check(bool ok, string name, string detail)
        {
            _log.Add((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
            if (!ok) _fail++;
            Console.WriteLine(_log[_log.Count - 1]);
        }

        [STAThread]
        public static int Main(string[] args)
        {
            string dir = args.Length > 0 ? args[0] : Path.Combine("docs", "m27-probe");
            Directory.CreateDirectory(dir);
            string img = Path.Combine(dir, "m27-image.png");
            MakeGradient(img, 480, 320);
            string big = Path.Combine(dir, "m27-big.bmp");
            MakeNoise(big, 2200, 1400);

            TestPixel();
            TestEditor(img, Path.Combine(dir, "m27-effects.pptx"), Path.Combine(dir, "m27-effects.nvppt"));
            TestRender(img);
            TestCompress(big);

            File.WriteAllLines(Path.Combine(dir, "m27-probe.txt"), _log.ToArray(), System.Text.Encoding.UTF8);
            Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
            return _fail == 0 ? 0 : 2;
        }

        private static void TestPixel()
        {
            using (var src = new Bitmap(24, 24, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(src)) g.Clear(Color.FromArgb(210, 210, 30, 20));
                using (var gray = ImageEffects.Apply(src, 0, 0, 0, true))
                {
                    var p = gray is Bitmap ? ((Bitmap)gray).GetPixel(12, 12) : Color.Empty;
                    Check(gray != src && Math.Abs(p.R - p.G) <= 2 && Math.Abs(p.G - p.B) <= 2,
                        "M27 grayscale", p.R + "," + p.G + "," + p.B);
                }
                using (var bright = ImageEffects.Apply(src, 50, 0, 0, false))
                {
                    var p = ((Bitmap)bright).GetPixel(12, 12);
                    Check(bright != src && p.R > 210, "M27 brightness lifts red", p.R.ToString());
                }
                using (var alpha = ImageEffects.Apply(src, 0, 0, 50, false))
                {
                    var p = ((Bitmap)alpha).GetPixel(12, 12);
                    Check(alpha != src && p.A >= 95 && p.A <= 115, "M27 transparency alpha", p.A.ToString());
                }
                var same = ImageEffects.Apply(src, 0, 0, 0, false);
                Check(ReferenceEquals(same, src), "M27 default effects reuse source", null);
            }
        }

        private static void TestEditor(string img, string pptx, string nvppt)
        {
            var ed = NewEditor(img);
            var el = ed.SelectedElement;
            var s = new ImageEffectSettings
            {
                Brightness = 35, Contrast = -20, Transparency = 40,
                Grayscale = true, BorderWidth = 4, BorderColor = Color.FromArgb(220, 60, 40), Shadow = true
            };
            Check(ed.SetSelectedImageEffects(s), "M27 apply image effects", null);
            Check(el.Brightness == 35 && el.Contrast == -20 && el.Transparency == 40, "M27 effect values", null);
            Check(el.Grayscale && el.BorderWidth == 4 && el.BorderColor.R == 220 && el.Shadow, "M27 gray/border/shadow flags", null);

            PptxIO.Save(ed.Deck, pptx);
            var back = PptxIO.Load(pptx);
            ShEle bi = null;
            foreach (var e in back.Pages[0].Elements) if (e.Kind == ShKind.Image) { bi = e; break; }
            Check(bi != null && bi.Brightness == 35 && bi.Contrast == -20 && bi.Transparency == 40,
                "M27 PPTX pixel effects roundtrip", null);
            Check(bi != null && bi.Grayscale && bi.BorderWidth == 4 && bi.Shadow, "M27 PPTX border/shadow roundtrip", null);
            string xml = ReadXml(pptx, "ppt/slides/slide1.xml");
            Check(xml.Contains("alphaModFix") && xml.Contains("grayscl") && xml.Contains("a:lum"),
                "M27 PPTX effect tags", null);
            Check(xml.Contains("outerShdw") && xml.Contains("w=\"50800\""), "M27 PPTX border/shadow tags", null);

            DeckIO.Save(ed.Deck, nvppt);
            var nb = DeckIO.Load(nvppt);
            ShEle ni = null;
            foreach (var e in nb.Pages[0].Elements) if (e.Kind == ShKind.Image) { ni = e; break; }
            Check(ni != null && ni.Brightness == 35 && ni.Contrast == -20 && ni.Transparency == 40
                && ni.Grayscale && ni.BorderWidth == 4 && ni.Shadow, "M27 NVPPT effects roundtrip", null);

            var empty = new ImageEffectSettings();
            Check(ed.SetSelectedImageEffects(empty), "M27 reset via empty settings", null);
            Check(el.Brightness == 0 && el.Transparency == 0 && !el.Shadow, "M27 reset values", null);
        }

        private static void TestRender(string img)
        {
            var ed = NewEditor(img);
            var el = ed.SelectedElement;
            var s = new ImageEffectSettings { Brightness = 40, Contrast = 15, BorderWidth = 5, BorderColor = Color.Red, Shadow = true };
            ed.SetSelectedImageEffects(s);
            using (var bmp = new Bitmap(1280, 720, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                    SlideRender.PaintSlide(g, ed.CurrentPage, new RectangleF(0, 0, 1280, 720));
                }
                Check(bmp.Width == 1280 && bmp.Height == 720, "M27 render canvas", null);
                var p = bmp.GetPixel((int)(el.X + el.W / 2), (int)(el.Y + el.H / 2));
                Check(p.R > 20 && p.G > 20, "M27 render image pixel", p.R + "," + p.G + "," + p.B);
                var shadow = bmp.GetPixel((int)(el.X + 10), (int)(el.Y + el.H + 4));
                Check(shadow.R < 245 || shadow.G < 245 || shadow.B < 245, "M27 shadow rendered", shadow.R + "," + shadow.G + "," + shadow.B);
            }
            bmpSave(ed, Path.Combine(Path.GetDirectoryName(img), "m27-image-effects.png"));
        }

        private static void bmpSave(SlideEditor ed, string path)
        {
            using (var bmp = new Bitmap(1280, 720, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                    SlideRender.PaintSlide(g, ed.CurrentPage, new RectangleF(0, 0, 1280, 720));
                }
                bmp.Save(path, ImageFormat.Png);
            }
        }

        private static void TestCompress(string big)
        {
            var ed = NewEditor(big);
            var el = ed.SelectedElement;
            int before, after;
            bool ok = ed.CompressSelectedImage(1920, 82, out before, out after);
            Check(ok, "M27 compress returns true", before + "->" + after);
            Check(before > after, "M27 compressed bytes smaller", before + "->" + after);
            using (var ms = new MemoryStream(el.ImageData))
            using (var im = Image.FromStream(ms))
                Check(im.Width == 1920 && im.Height == 1222, "M27 compressed dimensions", im.Width + "x" + im.Height);
            Check(el.ImageExt == "jpg", "M27 compressed ext", el.ImageExt);
        }

        private static SlideEditor NewEditor(string img)
        {
            var ed = new SlideEditor();
            ed.Deck.Pages.Clear();
            ed.Deck.Pages.Add(new SlidePage { Bg = Color.White });
            ed.Deck.Active = 0;
            ed.AddImage(img);
            return ed;
        }

        private static void MakeGradient(string path, int w, int h)
        {
            using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
            {
                for (int y = 0; y < h; y++)
                    for (int x = 0; x < w; x++)
                        bmp.SetPixel(x, y, Color.FromArgb(255,
                            (int)(40 + 180 * x / (float)w), (int)(70 + 120 * y / (float)h), 210));
                bmp.Save(path, ImageFormat.Png);
            }
        }

        private static void MakeNoise(string path, int w, int h)
        {
            using (var bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb))
            {
                var rnd = new Random(7);
                for (int y = 0; y < h; y++)
                    for (int x = 0; x < w; x++)
                        bmp.SetPixel(x, y, Color.FromArgb(rnd.Next(256), rnd.Next(256), rnd.Next(256)));
                bmp.Save(path, ImageFormat.Bmp);
            }
        }

        private static string ReadXml(string path, string part)
        {
            using (var zip = ZipFile.OpenRead(path))
            {
                var entry = zip.GetEntry(part);
                if (entry == null) return "";
                using (var s = entry.Open())
                using (var r = new StreamReader(s)) return r.ReadToEnd();
            }
        }
    }
}

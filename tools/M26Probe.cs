using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using NovaOffice.Slide;

namespace NovaOffice.Probe
{
    public static class M26Probe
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
            string dir = args.Length > 0 ? args[0] : Path.Combine("docs", "m26-probe");
            Directory.CreateDirectory(dir);
            string img1 = Path.Combine(dir, "m26-image-a.png");
            string img2 = Path.Combine(dir, "m26-image-b.png");
            MakeImage(img1, 480, 320, Color.FromArgb(40, 110, 220), Color.FromArgb(240, 180, 40));
            MakeImage(img2, 240, 240, Color.FromArgb(30, 168, 130), Color.FromArgb(200, 60, 90));

            TestCache(img1);
            TestSizeTools(img1, img2);
            TestFlip(img1, Path.Combine(dir, "m26-flip.pptx"), Path.Combine(dir, "m26-flip.nvppt"));
            TestPerformance(img1);

            File.WriteAllLines(Path.Combine(dir, "m26-probe.txt"), _log.ToArray(), System.Text.Encoding.UTF8);
            Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
            return _fail == 0 ? 0 : 2;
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

        private static void TestCache(string img)
        {
            byte[] data = File.ReadAllBytes(img);
            var a = SlideRender.GetCachedImage(data);
            var b = SlideRender.GetCachedImage(data);
            Check(a != null && a.Width == 480 && a.Height == 320, "PPT image decode", a == null ? "null" : a.Width + "x" + a.Height);
            Check(object.ReferenceEquals(a, b), "PPT image cache identity", null);

            var ed = NewEditor(img);
            Check(ed.SelectedElement != null && ed.SelectedElement.Kind == ShKind.Image, "PPT add image", null);
            Check(ed.SelectedElement.W == 480f && ed.SelectedElement.H == 320f, "PPT image display size", ed.SelectedElement.W + "x" + ed.SelectedElement.H);
        }

        private static void TestSizeTools(string img1, string img2)
        {
            var ed = NewEditor(img1);
            var el = ed.SelectedElement;
            float oldCx = el.X + el.W / 2f, oldCy = el.Y + el.H / 2f;

            Check(ed.ScaleSelectedImage(0.5f), "PPT scale image 50%", null);
            Check(Math.Abs(el.W - 240f) < 0.1f && Math.Abs(el.H - 160f) < 0.1f, "PPT scaled dimensions",
                el.W + "x" + el.H);
            Check(Math.Abs((el.X + el.W / 2f) - oldCx) < 0.1f && Math.Abs((el.Y + el.H / 2f) - oldCy) < 0.1f,
                "PPT scale keeps center", el.X + "," + el.Y);

            Check(ed.SetSelectedImageSize(640f, 500f), "PPT set image size", null);
            Check(el.W == 640f && el.H == 500f, "PPT exact size", el.W + "x" + el.H);
            ed.FitSelectedImageToSlide();
            Check(el.W <= Deck.SlideW * 0.9f + 0.1f && el.H <= Deck.SlideH * 0.82f + 0.1f, "PPT fit within page",
                el.W + "x" + el.H);
            Check(el.X >= 0 && el.Y >= 0 && el.X + el.W <= Deck.SlideW && el.Y + el.H <= Deck.SlideH,
                "PPT fit remains inside slide", el.X + "," + el.Y);

            ed.SetSelectedImageCrop(0.2f, 0.1f, 0.15f, 0.05f);
            Check(ed.ResetSelectedImageCrop(), "PPT reset crop", null);
            Check(el.CropLeft == 0f && el.CropTop == 0f && el.CropRight == 0f && el.CropBottom == 0f,
                "PPT crop cleared", null);

            float keepW = el.W, keepH = el.H;
            ed.SetSelectedImageCrop(0.18f, 0.05f, 0.1f, 0.05f);
            Check(ed.ReplaceSelectedImage(img2), "PPT replace image", null);
            Check(el.W == keepW && el.H == keepH, "PPT replace keeps frame", el.W + "x" + el.H);
            Check(Math.Abs(el.CropLeft - 0.18f) < 0.001f, "PPT replace keeps crop", el.CropLeft.ToString());
            var replaced = SlideRender.GetCachedImage(el.ImageData);
            Check(replaced != null && replaced.Width == 240 && replaced.Height == 240, "PPT replaced image data",
                replaced == null ? "null" : replaced.Width + "x" + replaced.Height);
        }

        private static void TestFlip(string img, string pptx, string nvppt)
        {
            var ed = NewEditor(img);
            var el = ed.SelectedElement;
            Check(ed.FlipSelectedImage(true), "PPT flip horizontal", null);
            Check(el.FlipH && !el.FlipV, "PPT horizontal flag", el.FlipH.ToString());
            Check(ed.FlipSelectedImage(false), "PPT flip vertical", null);
            Check(el.FlipH && el.FlipV, "PPT vertical flag", el.FlipV.ToString());

            PptxIO.Save(ed.Deck, pptx);
            var back = PptxIO.Load(pptx);
            ShEle bi = null;
            foreach (var e in back.Pages[0].Elements) if (e.Kind == ShKind.Image) { bi = e; break; }
            Check(bi != null && bi.FlipH && bi.FlipV, "PPTX flip roundtrip", bi == null ? "missing" : null);
            string xml = ReadXml(pptx, "ppt/slides/slide1.xml");
            Check(xml.Contains("flipH=\"1\"") && xml.Contains("flipV=\"1\""), "PPTX xfrm flip attributes", null);

            DeckIO.Save(ed.Deck, nvppt);
            var nb = DeckIO.Load(nvppt);
            ShEle ni = null;
            foreach (var e in nb.Pages[0].Elements) if (e.Kind == ShKind.Image) { ni = e; break; }
            Check(ni != null && ni.FlipH && ni.FlipV, "NVPPT flip roundtrip", ni == null ? "missing" : null);
        }

        private static string ReadXml(string path, string part)
        {
            using (var zip = System.IO.Compression.ZipFile.OpenRead(path))
            {
                var entry = zip.GetEntry(part);
                if (entry == null) return "";
                using (var s = entry.Open())
                using (var r = new StreamReader(s))
                    return r.ReadToEnd();
            }
        }

        private static void TestPerformance(string img)
        {            var ed = NewEditor(img);
            var page = ed.Deck.Current;
            using (var bmp = new Bitmap(1280, 720))
            using (var g = Graphics.FromImage(bmp))
            {
                SlideRender.PaintSlide(g, page, new RectangleF(0, 0, 1280, 720));
                var sw = Stopwatch.StartNew();
                for (int i = 0; i < 120; i++)
                    SlideRender.PaintSlide(g, page, new RectangleF(0, 0, 1280, 720));
                sw.Stop();
                Check(sw.ElapsedMilliseconds < 1500, "PPT 120 image repaints under 1.5s",
                    sw.ElapsedMilliseconds + "ms");
            }
        }

        private static void MakeImage(string path, int w, int h, Color bg, Color accent)
        {
            using (var bmp = new Bitmap(w, h))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(bg);
                    using (var br = new SolidBrush(accent))
                        g.FillRectangle(br, 0, 0, w / 3, h);
                    using (var br = new SolidBrush(Color.White))
                        g.DrawString("NOVA", new Font("Microsoft YaHei UI", Math.Max(14, h / 8), FontStyle.Bold),
                            br, w / 3 + 10, h / 2 - h / 10);
                }
                bmp.Save(path, ImageFormat.Png);
            }
        }
    }
}

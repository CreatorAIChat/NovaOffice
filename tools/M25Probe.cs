using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Windows.Forms;
using NovaOffice.Doc;
using NovaOffice.Slide;

namespace NovaOffice.Probe
{
    public static class M25Probe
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
            string dir = args.Length > 0 ? args[0] : Path.Combine("docs", "m25-probe");
            Directory.CreateDirectory(dir);

            TestWordToc(Path.Combine(dir, "m25-toc.docx"));
            TestWordPasteTable();
            TestPptCrop(Path.Combine(dir, "m25-crop.pptx"), Path.Combine(dir, "m25-crop.nvppt"), Path.Combine(dir, "m25-image.png"));
            TestPptClipboardTable();

            File.WriteAllLines(Path.Combine(dir, "m25-probe.txt"), _log.ToArray(), System.Text.Encoding.UTF8);
            Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
            return _fail == 0 ? 0 : 2;
        }

        private static DPara Para(string text, string style)
        {
            var p = new DPara { StyleName = style };
            p.Runs.Add(new DRun { Text = text, Size = style == "标题 1" ? 16f : 11f, Bold = style == "标题 1" });
            return p;
        }

        private static void TestWordToc(string path)
        {
            var ed = new DocEditor();
            var m = ed.Model;
            m.Paras.Clear();
            m.Paras.Add(Para("NOVA Office 产品手册", "标题 1"));
            m.Paras.Add(Para("第一章 快速开始", "标题 2"));
            for (int i = 0; i < 42; i++) m.Paras.Add(Para("正文段落 " + (i + 1), "正文"));
            m.Paras.Add(Para("第二章 表格与目录", "标题 2"));
            m.Paras.Add(Para("2.1 自动目录", "标题 3"));

            int n = ed.GenerateTableOfContents();
            Check(n == 4, "Word.TOC heading count", "headings=" + n);
            Check(ed.TocEntryCount == 4, "Word.TOC entry count", "entries=" + ed.TocEntryCount);
            bool hasPage2 = false;
            foreach (var p in m.Paras)
                if ((p.StyleName ?? "").StartsWith("目录 ") && p.Text.Contains("第二章") && p.Text.Contains("2"))
                    hasPage2 = true;
            Check(hasPage2, "Word.TOC page number from layout", null);

            DocxIO.Save(m, path);
            var back = DocxIO.Load(path);
            int entries = 0, title = 0;
            foreach (var p in back.Paras)
            {
                if (p.StyleName == "目录标题") title++;
                if ((p.StyleName ?? "").StartsWith("目录 ")) entries++;
            }
            Check(title == 1 && entries == 4, "Word.DOCX TOC styles roundtrip", "title=" + title + ", entries=" + entries);
            string xml = ReadXmlPart(path, "word/document.xml");
            Check(xml.Contains("NOVA7") && xml.Contains("NOVA8"), "Word.DOCX TOC pStyle ids", null);
        }

        private static void TestWordPasteTable()
        {
            Clipboard.SetText("区域\t销售额\t负责人\r\n华东\t1200\t王敏\r\n华南\t980\t李强");
            var ed = new DocEditor();
            ed.Model.Paras.Clear();
            ed.Model.Paras.Add(Para("从 Excel 粘贴：", "正文"));
            ed.PasteFromClipboard();
            DTable t = null;
            foreach (var p in ed.Model.Paras) if (p.Table != null) { t = p.Table; break; }
            Check(t != null, "Word paste TSV creates table", t == null ? "missing" : (t.Rows + "x" + t.Cols));
            if (t != null)
            {
                Check(t.Rows == 3 && t.Cols == 3, "Word pasted table size", t.Rows + "x" + t.Cols);
                Check(t.Get(0, 0) == "区域" && t.Get(2, 2) == "李强", "Word pasted table cells", t.Get(0, 0) + "/" + t.Get(2, 2));
            }
        }

        private static void TestPptCrop(string pptx, string nvppt, string imgPath)
        {
            using (var bmp = new Bitmap(120, 80))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.FromArgb(40, 110, 220));
                    using (var br = new SolidBrush(Color.FromArgb(220, 50, 50)))
                        g.FillRectangle(br, 0, 0, 48, 80);
                }
                bmp.Save(imgPath, ImageFormat.Png);
            }

            var ed = new SlideEditor();
            ed.Deck.Pages.Clear();
            var page = new SlidePage { Bg = Color.White };
            ed.Deck.Pages.Add(page);
            ed.Deck.Active = 0;
            ed.AddImage(imgPath);
            Check(ed.SelectedElement != null && ed.SelectedElement.Kind == ShKind.Image, "PPT add image", null);
            bool crop = ed.SetSelectedImageCrop(0.4f, 0f, 0f, 0f);
            Check(crop && Math.Abs(ed.SelectedElement.CropLeft - 0.4f) < 0.001f, "PPT set image crop", "left=" + ed.SelectedElement.CropLeft);

            PptxIO.Save(ed.Deck, pptx);
            var back = PptxIO.Load(pptx);
            ShEle bi = null;
            foreach (var e in back.Pages[0].Elements) if (e.Kind == ShKind.Image) { bi = e; break; }
            Check(bi != null && Math.Abs(bi.CropLeft - 0.4f) < 0.001f, "PPTX srcRect crop roundtrip", bi == null ? "missing" : ("left=" + bi.CropLeft));
            string xml = ReadXmlPart(pptx, "ppt/slides/slide1.xml");
            Check(xml.Contains("srcRect") && xml.Contains("l=\"40000\""), "PPTX XML a:srcRect", null);

            DeckIO.Save(ed.Deck, nvppt);
            var nb = DeckIO.Load(nvppt);
            ShEle ni = null;
            foreach (var e in nb.Pages[0].Elements) if (e.Kind == ShKind.Image) { ni = e; break; }
            Check(ni != null && Math.Abs(ni.CropLeft - 0.4f) < 0.001f, "NVPPT crop roundtrip", ni == null ? "missing" : ("left=" + ni.CropLeft));

            using (var canvas = new Bitmap(1280, 720))
            using (var g = Graphics.FromImage(canvas))
            {
                SlideRender.PaintSlide(g, back.Pages[0], new RectangleF(0, 0, 1280, 720));
                Color px = canvas.GetPixel(586, 360);
                Check(px.B > px.R, "PPT crop render removes left strip", "R=" + px.R + ", B=" + px.B);
            }
        }

        private static void TestPptClipboardTable()
        {
            var ed = new SlideEditor();
            ed.Deck.Pages.Clear();
            ed.Deck.Pages.Add(new SlidePage { Bg = Color.White });
            ed.Deck.Active = 0;
            Clipboard.SetText("项目\t状态\r\n甲\t完成\r\n乙\t进行中");
            bool pasted = ed.PasteObject();
            Check(pasted && ed.SelectedElement != null && ed.SelectedElement.Kind == ShKind.Table, "PPT paste TSV creates table", null);
            if (pasted)
            {
                var t = ed.SelectedElement;
                Check(t.TableRows == 3 && t.TableCols == 2 && t.TableCell(2, 1) == "进行中", "PPT pasted table cells",
                    t.TableRows + "x" + t.TableCols + " " + t.TableCell(2, 1));
                ed.CopySelectedObject();
                string tsv = Clipboard.GetText();
                Check(tsv.Contains("项目\t状态") && tsv.Contains("乙\t进行中"), "PPT table copy writes TSV", tsv.Replace("\r\n", " / "));
            }
        }

        private static string ReadXmlPart(string path, string part)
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
    }
}

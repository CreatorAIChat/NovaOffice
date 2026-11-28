using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Packaging;
using System.Xml;
using NovaOffice.Doc;
using NovaOffice.Slide;
using NovaOffice.Sheet;

namespace NovaOffice.Probe
{
    public static class M24Probe
    {
        private static int _fail;
        private static readonly List<string> _log = new List<string>();

        private static void Check(bool ok, string name, string detail)
        {
            _log.Add((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
            if (!ok) _fail++;
        }

        public static int Main(string[] args)
        {
            string dir = args.Length > 0 ? args[0] : Path.Combine("docs", "m24-probe");
            Directory.CreateDirectory(dir);

            TestWord(Path.Combine(dir, "m24-pagebreak-highlight.docx"));
            TestSheet(Path.Combine(dir, "m24-filter.xlsx"));
            TestPpt(Path.Combine(dir, "m24-table.pptx"), Path.Combine(dir, "m24-table.nvppt"));

            File.WriteAllLines(Path.Combine(dir, "m24-probe.txt"), _log.ToArray(), System.Text.Encoding.UTF8);
            foreach (string s in _log) Console.WriteLine(s);
            Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
            return _fail == 0 ? 0 : 2;
        }

        private static DPara Para(string text, DocStyle style)
        {
            var p = new DPara { StyleName = style == null ? "正文" : style.Name };
            p.Runs.Add(new DRun { Text = text, Size = style == null ? 11f : style.Size, Font = style == null ? "Microsoft YaHei" : style.Font });
            return p;
        }

        private static void TestWord(string path)
        {
            var m = DocModel.CreateBlank();
            m.Paras.Clear();
            var body = new DocStyle { Id = "NOVA1", Name = "正文", Size = 11f };
            m.Styles = DocModel.DefaultStyles();
            var p1 = Para("第一页：NOVA Office 分页与高亮测试。", m.Styles[0]);
            m.Paras.Add(p1);
            m.Paras.Add(Para("第二段正文，将被拆成新页。", m.Styles[0]));
            int off = p1.Runs[0].Text.Length / 2;
            int start = m.InsertPageBreak(off);
            Check(m.PageBreakCount >= 1, "Word.InsertPageBreak count", "count=" + m.PageBreakCount + ", newStart=" + start);

            var p3 = Para("高亮段落：重点内容。", m.Styles[0]);
            p3.Runs[0].Highlight = Color.FromArgb(255, 235, 120);
            m.Paras.Add(p3);

            DocxIO.Save(m, path);
            var back = DocxIO.Load(path);
            int pages = 0, hi = 0;
            foreach (var p in back.Paras)
            {
                if (p.PageBreakBefore) pages++;
                foreach (var r in p.Runs) if (r.Highlight.A > 0) hi++;
            }
            Check(back.Paras.Count == m.Paras.Count, "Word.DOCX paragraph count", back.Paras.Count + "/" + m.Paras.Count);
            Check(pages >= 1, "Word.DOCX w:pageBreakBefore roundtrip", "pages=" + pages);
            Check(hi >= 1, "Word.DOCX w:shd highlight roundtrip", "highlightedRuns=" + hi);
            Check(back.PageBreakCount >= 1, "Word.DOCX PageBreakCount", back.PageBreakCount.ToString());

            string xml = ReadXmlPart(path, "word/document.xml");
            Check(xml.Contains("w:pageBreakBefore"), "Word DOCX XML pageBreakBefore", null);
            Check(xml.Contains("w:shd") && xml.Contains("FFEB78".Substring(0, 6)), "Word DOCX XML shd fill", null);
        }

        private static void TestSheet(string path)
        {
            var wb = Workbook.CreateBlank();
            var sh = wb.Current;
            sh.SetRaw(0, 0, "区域"); sh.SetRaw(0, 1, "销售额"); sh.SetRaw(0, 2, "负责人");
            sh.SetRaw(1, 0, "华东"); sh.SetRaw(1, 1, "1200"); sh.SetRaw(1, 2, "王敏");
            sh.SetRaw(2, 0, "华南"); sh.SetRaw(2, 1, "980"); sh.SetRaw(2, 2, "李强");
            sh.SetRaw(3, 0, "华北"); sh.SetRaw(3, 1, "760"); sh.SetRaw(3, 2, "赵磊");
            sh.SetRaw(4, 0, "华东"); sh.SetRaw(4, 1, "1430"); sh.SetRaw(4, 2, "陈静");
            var f = new SheetFilter { R1 = 0, C1 = 0, R2 = 4, C2 = 2, Column = 0 };
            f.Allowed.Add("华东"); f.Allowed.Add("华南");
            sh.Filter = f;
            Check(sh.IsRowHidden(3), "Sheet filter hides 华北", "hidden(3)=" + sh.IsRowHidden(3));
            Check(!sh.IsRowHidden(1), "Sheet filter keeps 华东", "hidden(1)=" + sh.IsRowHidden(1));
            Check(sh.VisibleRowCount == 3, "Sheet visible row count", sh.VisibleRowCount.ToString());
            Check(sh.UniqueFilterValues().Count == 3, "Sheet unique filter values", sh.UniqueFilterValues().Count.ToString());

            XlsxIO.Save(wb, path);
            var lb = XlsxIO.Load(path);
            var lf = lb.Current.Filter;
            Check(lf != null, "XLSX autoFilter roundtrip", lf == null ? "null" : lf.Ref);
            if (lf != null)
            {
                Check(lf.Column == 0 && lf.Allowed.Count == 2, "XLSX filter column & values", "col=" + lf.Column + ", n=" + lf.Allowed.Count);
                Check(lb.Current.IsRowHidden(3) && !lb.Current.IsRowHidden(1), "XLSX hidden row derivation", null);
            }
            string xml = ReadXmlPart(path, "xl/worksheets/sheet1.xml");
            Check(xml.Contains("<autoFilter") && xml.Contains("filterColumn"), "XLSX XML autoFilter", null);
            Check(xml.Contains("hidden=\"1\""), "XLSX XML hidden row", null);
        }

        private static void TestPpt(string pptx, string nvppt)
        {
            var deck = Deck.CreateEmpty();
            deck.Pages.Clear();
            var page = new SlidePage { Bg = Color.White };
            var t = new ShEle
            {
                Kind = ShKind.Table, X = 120, Y = 120, W = 900, H = 360,
                TableRows = 4, TableCols = 3, FontSize = 22,
                TableHeaderFill = Color.FromArgb(232, 240, 248)
            };
            t.EnsureTable();
            string[] cells = { "季度", "收入", "同比", "Q1", "320万", "18%", "Q2", "410万", "25%", "Q3", "455万", "31%" };
            for (int i = 0; i < cells.Length && i < t.TableCells.Count; i++) t.TableCells[i] = cells[i];
            page.Elements.Add(t);
            deck.Pages.Add(page);
            deck.Active = 0;

            PptxIO.Save(deck, pptx);
            var back = PptxIO.Load(pptx);
            ShEle bt = null;
            foreach (var e in back.Pages[0].Elements) if (e.Kind == ShKind.Table) { bt = e; break; }
            Check(bt != null, "PPTX table roundtrip object", bt == null ? "missing" : (bt.TableRows + "x" + bt.TableCols));
            if (bt != null)
            {
                Check(bt.TableRows == 4 && bt.TableCols == 3, "PPTX table rows/cols", bt.TableRows + "x" + bt.TableCols);
                Check(bt.TableCell(1, 0) == "Q1" && bt.TableCell(2, 1) == "410万", "PPTX table cell text", bt.TableCell(1, 0) + "/" + bt.TableCell(2, 1));
                Check(bt.TableColWidths.Count == 3 && bt.TableRowHeights.Count == 4, "PPTX table grid sizes", bt.TableColWidths.Count + "/" + bt.TableRowHeights.Count);
                Check(bt.TableHeaderFill.A > 0, "PPTX table header fill", ThemeHex(bt.TableHeaderFill));
            }
            string xml = ReadXmlPart(pptx, "ppt/slides/slide1.xml");
            Check(xml.Contains("<a:tbl") && xml.Contains("drawingml/2006/table"), "PPTX XML a:tbl", null);
            Check(xml.Contains("<a:gridCol") && xml.Contains("<a:tc"), "PPTX XML grid & cells", null);

            DeckIO.Save(deck, nvppt);
            var nv = DeckIO.Load(nvppt);
            ShEle nt = null;
            foreach (var e in nv.Pages[0].Elements) if (e.Kind == ShKind.Table) { nt = e; break; }
            Check(nt != null && nt.TableRows == 4 && nt.TableCols == 3, "NVPPT table roundtrip", nt == null ? "missing" : nt.TableRows + "x" + nt.TableCols);
            if (nt != null) Check(nt.TableCell(3, 2) == "31%", "NVPPT table cell text", nt.TableCell(3, 2) + " count=" + nt.TableCells.Count + " first=" + (nt.TableCells.Count > 0 ? nt.TableCells[0] : ""));
        }

        private static string ThemeHex(Color c)
        {
            return c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");
        }

        private static string ReadXmlPart(string pkgPath, string partName)
        {
            using (var pkg = Package.Open(pkgPath, FileMode.Open, FileAccess.Read))
            {
                var part = pkg.GetPart(new Uri("/" + partName, UriKind.Relative));
                using (var s = part.GetStream())
                using (var sr = new StreamReader(s))
                    return sr.ReadToEnd();
            }
        }
    }
}

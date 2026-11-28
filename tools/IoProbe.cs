using System;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

// 保存→重开闭环探针：DOCX / XLSX / PPTX / 原生 NVPPT
internal static class IoProbe
{
    private static readonly StringBuilder Log = new StringBuilder();
    private static int _fail;

    private static void W(string s) { Log.AppendLine(s); Console.WriteLine(s); }

    private static void Check(bool ok, string name, string detail)
    {
        if (!ok) _fail++;
        W((ok ? "[PASS] " : "[FAIL] ") + name + (detail == null ? "" : "  -> " + detail));
    }

    private static void Main()
    {
        string dir = @"E:\NovaOffice\test_out";
        Directory.CreateDirectory(dir);

        // ---------- DOCX ----------
        try
        {
            var m = DocModel.CreateBlank();
            int p1 = m.InsertText(0, "季度经营分析报告\n", m.StyleAt(0));
            m.ApplyStyle(0, p1, r => { r.Bold = true; r.Size = 20; });
            int p2 = m.InsertText(p1, "本季度收入同比增长 23.5%，毛利率提升至 45.7%。\n", m.StyleAt(p1));
            int p3 = m.InsertText(p2, "重点：交付效率、客户续约、成本控制。", m.StyleAt(p2));
            m.ApplyParagraph(p1, p1, p => { p.Bullet = true; });
            m.ApplyStyle(p2, p3, r => { r.Italic = true; r.Color = Color.FromArgb(90, 96, 106); });
            m.Title = "季度经营分析";

            string docPath = Path.Combine(dir, "sample.docx");
            DocxIO.Save(m, docPath);
            var back = DocxIO.Load(docPath);
            var sb = new StringBuilder();
            foreach (var p in back.Paras) sb.Append("[" + p.Text + "]");
            W("docx paras: " + sb);
            Check(back.Paras.Count == m.Paras.Count, "DOCX 段落数一致", m.Paras.Count + " vs " + back.Paras.Count);
            Check(back.Paras[0].Text == "季度经营分析报告", "DOCX 首段文本", back.Paras[0].Text);
            Check(back.Paras[0].Runs[0].Bold && Math.Abs(back.Paras[0].Runs[0].Size - 20f) < 0.1f, "DOCX 标题加粗字号", "bold=" + back.Paras[0].Runs[0].Bold + " size=" + back.Paras[0].Runs[0].Size);
            Check(back.Paras[1].Bullet, "DOCX 项目符号", "bullet=" + back.Paras[1].Bullet);
            W("docx size=" + new FileInfo(docPath).Length);
        }
        catch (Exception e) { Check(false, "DOCX 闭环异常", e.ToString()); }

        // ---------- XLSX ----------
        try
        {
            var wb = Workbook.CreateEmpty();
            var sh = wb.Current;
            sh.Name = "销售明细";
            sh.SetRaw(0, 0, "产品"); sh.SetRaw(0, 1, "数量"); sh.SetRaw(0, 2, "单价"); sh.SetRaw(0, 3, "金额");
            for (int c = 0; c <= 3; c++) sh.StyleAt(0, c, true).Bold = true;
            sh.SetRaw(1, 0, "A 型"); sh.SetRaw(1, 1, "120"); sh.SetRaw(1, 2, "1999"); sh.SetRaw(1, 3, "=B2*C2");
            sh.SetRaw(2, 0, "B 型"); sh.SetRaw(2, 1, "80"); sh.SetRaw(2, 2, "2499"); sh.SetRaw(2, 3, "=B3*C3");
            sh.SetRaw(3, 0, "合计"); sh.SetRaw(3, 1, "=SUM(B2:B3)"); sh.SetRaw(3, 3, "=SUM(D2:D3)");
            sh.StyleAt(1, 3, true).NumFmt = 1;
            sh.StyleAt(2, 3, true).NumFmt = 1;
            sh.StyleAt(3, 3, true).NumFmt = 1;
            var note = new SheetModel { Name = "备注" };
            note.SetRaw(0, 0, "副表内容");
            wb.Sheets.Add(note);
            wb.Active = 0;

            string xlsxPath = Path.Combine(dir, "sample.xlsx");
            XlsxIO.Save(wb, xlsxPath);
            var back = XlsxIO.Load(xlsxPath);
            var calc = new CalcEngine(back);
            W("xlsx sheets: " + back.Sheets.Count + " / " + back.Sheets[0].Name + " / " + back.Sheets[1].Name);
            Check(back.Sheets.Count == 2, "XLSX 工作表数量", back.Sheets.Count.ToString());
            Check(back.Sheets[0].Name == "销售明细", "XLSX 工作表名（中文）", back.Sheets[0].Name);
            Check(calc.Display(back.Sheets[0], 1, 3) == "239,880.00", "XLSX 公式 D2", calc.Display(back.Sheets[0], 1, 3));
            Check(calc.Display(back.Sheets[0], 3, 3) == "439,800.00", "XLSX 公式合计 D4", calc.Display(back.Sheets[0], 3, 3));
            Check(back.Sheets[0].Peek(3, 3).Raw == "=SUM(D2:D3)", "XLSX 公式原文保留", back.Sheets[0].Peek(3, 3).Raw);
            Check(calc.Display(back.Sheets[1], 0, 0) == "副表内容", "XLSX 第二表内容", calc.Display(back.Sheets[1], 0, 0));
            Check(back.Sheets[0].Peek(0, 0).Style.Bold, "XLSX 表头加粗", "bold=" + back.Sheets[0].Peek(0, 0).Style.Bold);
            W("xlsx size=" + new FileInfo(xlsxPath).Length);
            DumpZip(xlsxPath);
        }
        catch (Exception e) { Check(false, "XLSX 闭环异常", e.ToString()); }

        // ---------- PPTX ----------
        try
        {
            var deck = Deck.CreateEmpty();
            var s1 = deck.Pages[0];
            s1.Elements[0].Text = "二〇二六年度产品路线";
            var card = new ShEle { Kind = ShKind.Rect, X = 96, Y = 420, W = 300, H = 160, Fill = Color.FromArgb(10, 10, 12), Line = Color.Transparent };
            s1.Elements.Add(card);
            s1.Elements.Add(new ShEle { Kind = ShKind.Text, X = 120, Y = 452, W = 260, H = 60, Text = "NOVA 桌面套件", FontSize = 28, Bold = true, Color = Color.White });

            var s2 = new SlidePage { Bg = Color.FromArgb(10, 10, 12) };
            s2.Elements.Add(new ShEle { Kind = ShKind.Text, X = 90, Y = 300, W = 1100, H = 100, Text = "谢谢观看", FontSize = 48, Bold = true, Color = Color.White, Align = ShAlign.Center });
            deck.Pages.Add(s2);

            string pptxPath = Path.Combine(dir, "sample.pptx");
            PptxIO.Save(deck, pptxPath);
            var back = PptxIO.Load(pptxPath);
            W("pptx pages=" + back.Pages.Count + " p1=" + back.Pages[0].Elements.Count + " p2=" + back.Pages[1].Elements.Count + " text=" + back.Pages[1].Elements[0].Text);
            Check(back.Pages.Count == 2, "PPTX 页数", back.Pages.Count.ToString());
            Check(back.Pages[0].Elements.Count == 5, "PPTX 首页元素数", back.Pages[0].Elements.Count.ToString());
            Check(back.Pages[0].Elements[0].Text == "二〇二六年度产品路线", "PPTX 标题文本", back.Pages[0].Elements[0].Text);
            Check(Math.Abs(back.Pages[0].Elements[0].FontSize - 54f) < 1f, "PPTX 字号", back.Pages[0].Elements[0].FontSize.ToString());
            Check(back.Pages[1].Elements[0].Text == "谢谢观看", "PPTX 第二页文本", back.Pages[1].Elements[0].Text);
            W("pptx size=" + new FileInfo(pptxPath).Length);
            DumpZip(pptxPath);
        }
        catch (Exception e) { Check(false, "PPTX 闭环异常", e.ToString()); }

        // ---------- 原生 NVPPT ----------
        try
        {
            var deck = Deck.CreateEmpty();
            deck.Pages.Add(new SlidePage());
            string nv = Path.Combine(dir, "sample.nvppt");
            DeckIO.Save(deck, nv);
            var back = DeckIO.Load(nv);
            Check(back.Pages.Count == deck.Pages.Count, "NVPPT 页数", back.Pages.Count.ToString());
            Check(back.Pages[0].Elements.Count == deck.Pages[0].Elements.Count, "NVPPT 首页元素数", back.Pages[0].Elements.Count.ToString());
        }
        catch (Exception e) { Check(false, "NVPPT 闭环异常", e.ToString()); }

        // ---------- 模板生成 ----------
        try
        {
            ShellIntegration.EnsureTemplates(true);
            Check(File.Exists(ShellIntegration.DocTemplate), "模板 文字", ShellIntegration.DocTemplate);
            Check(File.Exists(ShellIntegration.SheetTemplate), "模板 表格", ShellIntegration.SheetTemplate);
            Check(File.Exists(ShellIntegration.SlideTemplate), "模板 演示", ShellIntegration.SlideTemplate);
            Check(DocxIO.Load(ShellIntegration.DocTemplate).Paras.Count >= 1, "模板 文字可解析", "");
            Check(XlsxIO.Load(ShellIntegration.SheetTemplate).Sheets.Count >= 1, "模板 表格可解析", "");
            var td = DeckIO.Load(ShellIntegration.SlideTemplate);
            Check(td.Pages.Count == 1 && td.Pages[0].Elements.Count >= 3, "模板 演示含占位元素", td.Pages.Count + "页/" + (td.Pages.Count > 0 ? td.Pages[0].Elements.Count : 0) + "元素");
        }
        catch (Exception e) { Check(false, "模板生成异常", e.ToString()); }

        W("FAILCOUNT=" + _fail);
        File.WriteAllText(@"E:\NovaOffice\probe_io.log", Log.ToString(), Encoding.UTF8);
    }

    private static void DumpZip(string path)
    {
        using (var zip = ZipFile.OpenRead(path))
        {
            foreach (var e in zip.Entries)
            {
                if (!e.FullName.EndsWith(".xml") && !e.FullName.EndsWith(".rels")) continue;
                try
                {
                    using (var s = e.Open())
                    {
                        var doc = new XmlDocument();
                        doc.Load(s);
                        W("  part ok: " + e.FullName + " (" + e.Length + "B)");
                    }
                }
                catch (Exception ex) { Check(false, "XML 部件非法 " + e.FullName, ex.Message); }
            }
        }
    }
}

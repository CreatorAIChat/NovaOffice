using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using NovaOffice.Doc;
using NovaOffice.IO;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class LegacyProbe
{
    private static StringBuilder _log = new StringBuilder();
    private static void W(string s) { _log.AppendLine(s); Console.WriteLine(s); }

    private static void Main()
    {
        string dir = @"E:\NovaOffice\_legacy";

        try
        {
            var doc = DocReader.Load(Path.Combine(dir, "test.doc"));
            W("DOC 段落=" + doc.Paras.Count + " 字符=" + doc.CharCount);
            var sb = new StringBuilder();
            for (int i = 0; i < doc.Paras.Count; i++)
            {
                sb.Append(doc.Paras[i].Text.Replace("\t", "→"));
                if (sb.Length > 400) break;
                sb.Append(" | ");
            }
            W("DOC 内容: " + sb);
        }
        catch (Exception e) { W("DOC 失败: " + e); }

        try
        {
            var wb = XlsReader.Load(Path.Combine(dir, "test.xls"));
            W("XLS 工作表=" + wb.Sheets.Count);
            var calc = new CalcEngine(wb);
            foreach (var sh in wb.Sheets)
            {
                W("  表[" + sh.Name + "] 行=" + sh.UsedRows + " 列=" + sh.UsedCols);
                for (int r = 0; r <= Math.Min(4, sh.UsedRows); r++)
                {
                    var line = new StringBuilder();
                    for (int c = 0; c <= Math.Min(4, sh.UsedCols); c++)
                    {
                        line.Append(calc.Display(sh, r, c));
                        line.Append(" | ");
                    }
                    W("    " + line);
                }
            }
        }
        catch (Exception e) { W("XLS 失败: " + e); }

        try
        {
            var deck = PptReader.Load(Path.Combine(dir, "test.ppt"));
            W("PPT 页数=" + deck.Pages.Count);
            for (int i = 0; i < deck.Pages.Count && i < 5; i++)
            {
                var p = deck.Pages[i];
                var t = new StringBuilder();
                foreach (var e in p.Elements) if (!string.IsNullOrEmpty(e.Text)) t.Append("[" + e.Text.Replace("\n", "/") + "]");
                W("  第" + (i + 1) + "页 " + t);
            }
        }
        catch (Exception e) { W("PPT 失败: " + e); }

        try
        {
            var rtf = RtfReader.Load(Path.Combine(dir, "test.rtf"));
            W("RTF 段落=" + rtf.Paras.Count);
            var t = new StringBuilder();
            foreach (var p in rtf.Paras) { t.Append(p.Text); if (t.Length > 300) break; }
            W("RTF 内容: " + t);
        }
        catch (Exception e) { W("RTF 失败: " + e); }

        try
        {
            string err;
            string tmp = LegacyConvert.Convert(Path.Combine(dir, "test.doc"), out err);
            W("转换 DOC => " + tmp + " err=" + err);
            if (tmp != null)
            {
                var back = DocxIO.Load(tmp);
                W("  回读 DOCX 段落=" + back.Paras.Count + " 首段=" + back.Paras[0].Text);
                File.Delete(tmp);
            }
        }
        catch (Exception e) { W("转换 DOC 失败: " + e); }

        try
        {
            string err;
            string tmp = LegacyConvert.Convert(Path.Combine(dir, "test.xls"), out err);
            W("转换 XLS => " + tmp + " err=" + err);
            if (tmp != null)
            {
                var back = XlsxIO.Load(tmp);
                W("  回读 XLSX 表=" + back.Sheets.Count + " 首表=" + back.Sheets[0].Name);
                File.Delete(tmp);
            }
        }
        catch (Exception e) { W("转换 XLS 失败: " + e); }

        try
        {
            string err;
            string tmp = LegacyConvert.Convert(Path.Combine(dir, "test.ppt"), out err);
            W("转换 PPT => " + tmp + " err=" + err);
            if (tmp != null)
            {
                var back = PptxIO.Load(tmp);
                W("  回读 PPTX 页=" + back.Pages.Count + " 元素=" + back.Pages[0].Elements.Count);
                File.Delete(tmp);
            }
        }
        catch (Exception e) { W("转换 PPT 失败: " + e); }

        try
        {
            var doc = DocReader.Load(Path.Combine(dir, "SampleDoc.doc"));
            W("SampleDoc 段落=" + doc.Paras.Count + " 字符=" + doc.CharCount);
            var sb = new StringBuilder();
            for (int i = 0; i < doc.Paras.Count && i < 8; i++) sb.Append("[" + doc.Paras[i].Text + "]");
            W("SampleDoc 内容: " + sb);
        }
        catch (Exception e) { W("SampleDoc 失败: " + e.Message); }

        try
        {
            var wb = XlsReader.Load(Path.Combine(dir, "3dFormulas.xls"));
            var calc = new CalcEngine(wb);
            W("3dFormulas 表=" + wb.Sheets.Count);
            foreach (var sh in wb.Sheets)
            {
                W("  表[" + sh.Name + "] 行=" + sh.UsedRows + " 列=" + sh.UsedCols);
                for (int r = 0; r <= Math.Min(6, sh.UsedRows); r++)
                {
                    var line = new StringBuilder();
                    for (int c = 0; c <= Math.Min(5, sh.UsedCols); c++) line.Append(calc.Display(sh, r, c) + " | ");
                    W("    " + line);
                }
            }
        }
        catch (Exception e) { W("3dFormulas 失败: " + e.Message); }

        try
        {
            var deck = PptReader.Load(Path.Combine(dir, "SampleShow.ppt"));
            W("SampleShow 页数=" + deck.Pages.Count);
            for (int i = 0; i < deck.Pages.Count && i < 4; i++)
            {
                var t = new StringBuilder();
                foreach (var e in deck.Pages[i].Elements) if (!string.IsNullOrEmpty(e.Text)) t.Append("[" + e.Text.Replace("\n", "/") + "]");
                W("  第" + (i + 1) + "页 " + t);
            }
        }
        catch (Exception e) { W("SampleShow 失败: " + e.Message); }

        File.WriteAllText(@"E:\NovaOffice\_legacy\legacy.log", _log.ToString(), Encoding.UTF8);
    }
}

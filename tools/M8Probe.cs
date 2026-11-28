using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class M8Probe
{
    private static int _fail;

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : " :: " + detail));
        if (!ok) _fail++;
    }

    [STAThread]
    private static void Main()
    {
        string output = "E:\\NovaOffice\\docs\\m8-probe";
        Directory.CreateDirectory(output);

        try
        {
            var doc = new DocEditor();
            var insert = typeof(DocEditor).GetMethod("InsertText", BindingFlags.Instance | BindingFlags.NonPublic);
            insert.Invoke(doc, new object[] { "NOVA OFFICE M8 文字测试\n第二段：字体、对齐、查找替换、打印与 PDF。" });
            Check(doc.Model.Paras.Count >= 2, "DOC_TEXT", "paras=" + doc.Model.Paras.Count);
            Check(doc.PageCount >= 1, "DOC_PAGE", "pages=" + doc.PageCount);

            doc.SelectAllContent();
            doc.SetFontFamily("Microsoft YaHei UI");
            doc.SetFontSize(14f);
            doc.ToggleBold();
            Check(doc.CurrentBold, "DOC_BOLD", "bold=" + doc.CurrentBold);
            Check(doc.SelectionLength > 0, "DOC_SELECT", "len=" + doc.SelectionLength);

            int replaced = doc.ReplaceAll("测试", "TEST", false);
            Check(replaced >= 1, "DOC_REPLACE_ALL", "count=" + replaced);
            Check(doc.FindNext("第二段", false), "DOC_FIND", "found");
            doc.SetAlign(HAlign.Center);
            doc.SelectAllContent();
            doc.SetAlign(HAlign.Justify);
            doc.SetAlign(HAlign.Right);
            doc.SetAlign(HAlign.Left);

            doc.InsertTable(3, 4);
            Check(doc.IsEditingTable, "DOC_TABLE_ENTER", "editing");
            int before = doc.Model.Paras.Count;
            doc.TableInsertRow();
            doc.TableInsertCol();
            doc.TableDeleteRow();
            doc.TableDeleteCol();
            doc.ExitTableEdit();
            Check(doc.Model.Paras.Count >= before, "DOC_TABLE_OPS", "paras=" + doc.Model.Paras.Count);

            string docx = Path.Combine(output, "m8.docx");
            doc.SaveTo(docx);
            Check(File.Exists(docx) && new FileInfo(docx).Length > 1000, "DOC_SAVE_DOCX", new FileInfo(docx).Length.ToString());
            var doc2 = new DocEditor();
            doc2.LoadFile(docx);
            Check(doc2.Model.CharCount >= 20, "DOC_RELOAD", "chars=" + doc2.Model.CharCount);

            var docPages = DocPrinter.RenderPages(doc.Model, 1f);
            Check(docPages.Count == doc.PageCount, "DOC_PRINTER", "pages=" + docPages.Count);
            string docPdf = Path.Combine(output, "m8-doc.pdf");
            PdfExport.Save(docPdf, docPages, Repeat(new SizeF(595, 842), docPages.Count), "NOVA M8 Doc");
            Check(IsPdf(docPdf), "DOC_PDF", new FileInfo(docPdf).Length.ToString());
            foreach (var b in docPages) b.Dispose();

            var sheet = new SheetEditor();
            sheet.NewBlank();
            var ws = sheet.Workbook.Current;
            ws.SetRaw(0, 0, "3"); ws.SetRaw(0, 1, "三");
            ws.SetRaw(1, 0, "1"); ws.SetRaw(1, 1, "一");
            ws.SetRaw(2, 0, "2"); ws.SetRaw(2, 1, "二");
            sheet.MarkDirty();
            bool sorted = sheet.SortSelection(true);
            Check(sorted, "SHEET_SORT", "asc=" + sorted);
            Check(ws.Peek(0, 0) != null && ws.Peek(0, 0).Raw == "1", "SHEET_SORT_ORDER",
                ws.Peek(0, 0) == null ? "null" : ws.Peek(0, 0).Raw);

            sheet.SetFillColor(Color.FromArgb(255, 236, 246));
            sheet.SetTextColor(Color.FromArgb(192, 0, 32));
            sheet.CycleNumberFormat();
            Check(sheet.CurrentNumberFormat >= 0, "SHEET_NUMFMT", "fmt=" + sheet.CurrentNumberFormat);
            Check(sheet.FindNext("一", false), "SHEET_FIND", "found");
            Check(sheet.ReplaceAll("一", "ONE", false) >= 1, "SHEET_REPLACE", "replaced");
            sheet.AutoFitSelectedColumns();
            Check(sheet.AddWorksheet(), "SHEET_ADD", "count=" + sheet.WorksheetCount);
            Check(sheet.RenameWorksheet("数据二"), "SHEET_RENAME", sheet.CurrentSheetName);
            sheet.DeleteWorksheet();
            Check(sheet.WorksheetCount >= 1, "SHEET_DELETE", "count=" + sheet.WorksheetCount);

            string xlsx = Path.Combine(output, "m8.xlsx");
            sheet.SaveTo(xlsx);
            Check(File.Exists(xlsx) && new FileInfo(xlsx).Length > 1000, "SHEET_SAVE_XLSX", new FileInfo(xlsx).Length.ToString());
            var sheet2 = new SheetEditor();
            sheet2.LoadFile(xlsx);
            Check(sheet2.Workbook.Current.UsedRows >= 2, "SHEET_RELOAD", "rows=" + sheet2.Workbook.Current.UsedRows);

            var formulaSheet = new SheetEditor();
            string formulaXlsx = Path.Combine(output, "m8-formula.xlsx");
            formulaSheet.SaveTo(formulaXlsx);
            Check(File.Exists(formulaXlsx) && new FileInfo(formulaXlsx).Length > 1000, "SHEET_FORMULA_SAVE",
                new FileInfo(formulaXlsx).Length.ToString());
            var formulaReload = new SheetEditor();
            formulaReload.LoadFile(formulaXlsx);
            Check(formulaReload.Workbook.Current.UsedRows >= 3, "SHEET_FORMULA_RELOAD",
                "rows=" + formulaReload.Workbook.Current.UsedRows);

            var sheetPages = SheetPrinter.RenderPages(sheet.Workbook, 1f);
            Check(sheetPages.Count >= 1, "SHEET_PRINTER", "pages=" + sheetPages.Count);
            string sheetPdf = Path.Combine(output, "m8-sheet.pdf");
            PdfExport.Save(sheetPdf, sheetPages, Repeat(new SizeF(842, 595), sheetPages.Count), "NOVA M8 Sheet");
            Check(IsPdf(sheetPdf), "SHEET_PDF", new FileInfo(sheetPdf).Length.ToString());
            foreach (var b in sheetPages) b.Dispose();

            var slide = new SlideEditor();
            slide.AddTextBox();
            Check(slide.HasSelectedObject, "SLIDE_TEXTBOX", "selected");
            slide.SetFontSize(32f);
            slide.SetTextColor(Color.FromArgb(0, 122, 255));
            slide.ToggleBold();
            slide.CopySelectedObject();
            Check(slide.PasteObject(), "SLIDE_PASTE", "pasted");
            slide.BringFront();
            slide.SendBack();
            slide.SetSlideBackground(Color.FromArgb(23, 26, 33));
            slide.AddRect();
            slide.SetFillColor(Color.FromArgb(0, 200, 180));
            slide.SetLineColor(Color.FromArgb(255, 255, 255));
            slide.ApplyLayout(1);
            Check(slide.SlideCount >= 1, "SLIDE_COUNT", "slides=" + slide.SlideCount);
            Check(slide.FindNext("标题", false), "SLIDE_FIND", "found");
            slide.ReplaceAll("标题", "TITLE", false);
            slide.GrowFont();
            slide.ShrinkFont();
            slide.CycleAlign();

            string pptx = Path.Combine(output, "m8.pptx");
            slide.SaveTo(pptx);
            Check(File.Exists(pptx) && new FileInfo(pptx).Length > 1000, "SLIDE_SAVE_PPTX", new FileInfo(pptx).Length.ToString());
            var slide2 = new SlideEditor();
            slide2.LoadFile(pptx);
            Check(slide2.SlideCount >= 1, "SLIDE_RELOAD", "slides=" + slide2.SlideCount);

            var slidePages = SlidePrinter.RenderPages(slide.Deck, 1f);
            Check(slidePages.Count >= 1, "SLIDE_PRINTER", "pages=" + slidePages.Count);
            string slidePdf = Path.Combine(output, "m8-slide.pdf");
            PdfExport.Save(slidePdf, slidePages, Repeat(new SizeF(960, 540), slidePages.Count), "NOVA M8 Slide");
            Check(IsPdf(slidePdf), "SLIDE_PDF", new FileInfo(slidePdf).Length.ToString());
            foreach (var b in slidePages) b.Dispose();
        }
        catch (Exception ex)
        {
            Check(false, "EXCEPTION", ex.ToString());
        }

        Console.WriteLine("FAILCOUNT=" + _fail);
    }

    private static List<SizeF> Repeat(SizeF s, int n)
    {
        var list = new List<SizeF>();
        for (int i = 0; i < n; i++) list.Add(s);
        return list;
    }

    private static bool IsPdf(string path)
    {
        if (!File.Exists(path) || new FileInfo(path).Length < 1024) return false;
        using (var fs = File.OpenRead(path))
        {
            byte[] head = new byte[5];
            fs.Read(head, 0, 5);
            if (System.Text.Encoding.ASCII.GetString(head) != "%PDF-") return false;
            fs.Seek(-8, SeekOrigin.End);
            byte[] tail = new byte[8];
            fs.Read(tail, 0, 8);
            return System.Text.Encoding.ASCII.GetString(tail).Contains("%%EOF");
        }
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class M9Probe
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
        string dir = "E:\\NovaOffice\\docs\\m9-probe";
        Directory.CreateDirectory(dir);
        try
        {
            var doc = new DocEditor();
            doc.SetHeaderFooter("NOVA 机密 · {page}/{pages}", "内部资料");
            doc.SetPageNumbers(true);
            string docx = Path.Combine(dir, "m9-header.docx");
            DocxIO.Save(doc.Model, docx);
            Check(File.Exists(docx), "DOCX_HEADER_SAVE", new FileInfo(docx).Length.ToString());
            var loaded = DocxIO.Load(docx);
            Check(loaded.HeaderText.Contains("NOVA 机密"), "DOCX_HEADER_LOAD", loaded.HeaderText);
            Check(loaded.HeaderText.Contains("{page}") && loaded.HeaderText.Contains("{pages}"), "DOCX_HEADER_TOKENS", loaded.HeaderText);
            Check(loaded.FooterText.Contains("内部资料"), "DOCX_FOOTER_LOAD", loaded.FooterText);
            Check(loaded.PageNumbers, "DOCX_PAGENUM_LOAD", loaded.PageNumbers.ToString());
            var pages = DocPrinter.RenderPages(loaded, 1f);
            Check(pages.Count > 0, "DOC_PRINT_CHROME", pages.Count.ToString());
            foreach (var b in pages) b.Dispose();

            doc.AddComment("请核对本段数据来源");
            string docx2 = Path.Combine(dir, "m9-comments.docx");
            DocxIO.Save(doc.Model, docx2);
            var loaded2 = DocxIO.Load(docx2);
            Check(loaded2.Comments.Count == 1, "DOCX_COMMENTS_COUNT", loaded2.Comments.Count.ToString());
            Check(loaded2.Comments.Count == 1 && loaded2.Comments[0].Text.Contains("数据来源"), "DOCX_COMMENTS_TEXT",
                loaded2.Comments.Count == 0 ? "" : loaded2.Comments[0].Text);
            Check(loaded2.Comments.Count == 1 && loaded2.Comments[0].P1 == 0, "DOCX_COMMENTS_ANCHOR",
                loaded2.Comments.Count == 0 ? "" : loaded2.Comments[0].P1.ToString());
        }
        catch (Exception ex)
        {
            _fail++;
            Console.WriteLine("FAIL DOC_EXCEPTION :: " + ex.GetType().Name + " " + ex.Message);
        }

        try
        {
            var sheet = new SheetEditor();
            sheet.SetValidationOnSelection("是, 否");
            Check(sheet.Workbook.Current.ValidationAt(0, 0) != null, "SHEET_VALIDATION_UI_SET", "A1");
            Check(sheet.ActiveValidationOptions.Contains("是") && sheet.ActiveValidationOptions.Contains("否"),
                "SHEET_VALIDATION_UI_OPTIONS", sheet.ActiveValidationOptions);
            sheet.ClearValidationOnSelection();
            Check(sheet.Workbook.Current.ValidationAt(0, 0) == null, "SHEET_VALIDATION_UI_CLEAR", "A1");
            sheet.SetValidationOnSelection("待处理,进行中,已完成");
            sheet.Workbook.Current.SetRaw(0, 0, "待处理");
            string xlsx = Path.Combine(dir, "m9-validation.xlsx");
            XlsxIO.Save(sheet.Workbook, xlsx);
            var wb = XlsxIO.Load(xlsx);
            Check(wb.Current.Validations.Count == 1, "XLSX_VALIDATION_COUNT", wb.Current.Validations.Count.ToString());
            Check(wb.Current.Validations.Count > 0 && wb.Current.Validations[0].Options.Count == 3,
                "XLSX_VALIDATION_OPTIONS", wb.Current.Validations.Count > 0 ? wb.Current.Validations[0].Ref : "");

            sheet.SetConditionalOnSelection(CondFmtKind.Greater, 10, 0, "", System.Drawing.Color.FromArgb(255, 255, 199, 206));
            Check(sheet.Workbook.Current.ConditionAt(0, 0) != null, "SHEET_COND_UI_SET", "A1");
            Check(sheet.ConditionalSummary.Contains("大于"), "SHEET_COND_UI_SUMMARY", sheet.ConditionalSummary);
            sheet.Workbook.Current.SetRaw(0, 0, "42");
            string xlsx2 = Path.Combine(dir, "m9-conditional.xlsx");
            XlsxIO.Save(sheet.Workbook, xlsx2);
            var wb2 = XlsxIO.Load(xlsx2);
            Check(wb2.Current.Conditionals.Count == 1, "XLSX_COND_COUNT", wb2.Current.Conditionals.Count.ToString());
            Check(wb2.Current.Conditionals.Count > 0 && wb2.Current.Conditionals[0].Kind == CondFmtKind.Greater,
                "XLSX_COND_KIND", wb2.Current.Conditionals.Count == 0 ? "" : wb2.Current.Conditionals[0].Kind.ToString());
            Check(wb2.Current.Conditionals.Count > 0 && wb2.Current.Conditionals[0].Value1 == 10,
                "XLSX_COND_VALUE", wb2.Current.Conditionals.Count == 0 ? "" : wb2.Current.Conditionals[0].Value1.ToString());
            sheet.ClearConditionalOnSelection();
            Check(sheet.Workbook.Current.ConditionAt(0, 0) == null, "SHEET_COND_UI_CLEAR", "A1");
        }
        catch (Exception ex)
        {
            _fail++;
            Console.WriteLine("FAIL SHEET_EXCEPTION :: " + ex.GetType().Name + " " + ex.Message);
        }

        try
        {
            var slide = new SlideEditor();
            slide.CycleTransition();
            Check(slide.CurrentTransition == SlideTransition.Fade, "PPT_TRANSITION_CYCLE", slide.TransitionName);
            string pptx = Path.Combine(dir, "m9-transition.pptx");
            PptxIO.Save(slide.Deck, pptx);
            var deck = PptxIO.Load(pptx);
            Check(deck.Pages[0].Transition == SlideTransition.Fade, "PPT_TRANSITION_LOAD", deck.Pages[0].Transition.ToString());

            slide.SetNotes("开场先讲背景，再展示本季度增长数据。");
            Check(slide.CurrentNotes.Contains("本季度"), "PPT_NOTES_UI_SET", slide.CurrentNotes);
            string pptx2 = Path.Combine(dir, "m9-notes.pptx");
            PptxIO.Save(slide.Deck, pptx2);
            var deck2 = PptxIO.Load(pptx2);
            Check(deck2.Pages[0].Notes.Contains("本季度"), "PPT_NOTES_LOAD", deck2.Pages[0].Notes);
        }
        catch (Exception ex)
        {
            _fail++;
            Console.WriteLine("FAIL SLIDE_EXCEPTION :: " + ex.GetType().Name + " " + ex.Message);
        }

        Console.WriteLine("FAILCOUNT=" + _fail);
    }
}

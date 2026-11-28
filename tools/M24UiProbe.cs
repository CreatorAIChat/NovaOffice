using System;
using System.Collections;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class M24UiProbe
{
    private static int _fail;
    private static MainForm _form;
    private static IList _editors;

    private static IEditor Active { get { return (IEditor)_editors[_editors.Count - 1]; } }

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m24-probe";
        Directory.CreateDirectory(dir);
        _form = new MainForm();
        _form.ClientSize = new Size(1400, 880);
        _form.ShowInTaskbar = false;
        _form.Location = new Point(-4000, 0);
        _form.Show();
        Application.DoEvents();

        var newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var buildRibbon = typeof(MainForm).GetMethod("BuildRibbon", BindingFlags.Instance | BindingFlags.NonPublic);
        _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

        // Word：分页符 + 高亮
        newDoc.Invoke(_form, new object[] { EditorKind.Doc });
        Application.DoEvents();
        var doc = (DocEditor)Active;
        doc.Model.Paras.Clear();
        var title = new DPara { StyleName = "标题 1" };
        title.Runs.Add(new DRun { Text = "NOVA 1.11 分页符与文字高亮", Size = 22, Bold = true, Color = Color.FromArgb(24, 26, 30) });
        doc.Model.Paras.Add(title);
        var p1 = new DPara { StyleName = "正文" };
        p1.Runs.Add(new DRun { Text = "第一页正文。选中文字后点击「高亮」即可加底色，", Size = 11 });
        p1.Runs.Add(new DRun { Text = "这段是高亮重点", Size = 11, Highlight = Color.FromArgb(255, 235, 120) });
        p1.Runs.Add(new DRun { Text = "，保存为 DOCX 时写入 w:shd。", Size = 11 });
        doc.Model.Paras.Add(p1);
        var p2 = new DPara { StyleName = "正文", PageBreakBefore = true };
        p2.Runs.Add(new DRun { Text = "第二页：插入分页符后，此段强制从新页开始，DOCX 写入 w:pageBreakBefore。", Size = 11 });
        doc.Model.Paras.Add(p2);
        buildRibbon.Invoke(_form, new object[] { 1 });
        typeof(DocEditor).GetField("_layoutDirty", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(doc, true);
        doc.Invalidate(); doc.Refresh(); Application.DoEvents();
        Shot(Path.Combine(dir, "m24-doc-highlight.png"));
        buildRibbon.Invoke(_form, new object[] { 2 });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m24-doc-pagebreak.png"));
        Check(doc.Model.PageBreakCount >= 1, "DOC_UI pagebreak", doc.Model.PageBreakCount.ToString());
        Check(doc.Model.TextInRange(0, doc.Model.Length).Contains("高亮重点"), "DOC_UI highlight text", null);
        var layout = typeof(DocEditor).GetField("_layout", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(doc);
        int layoutPages = layout == null ? 0 : (int)layout.GetType().GetField("Pages").GetValue(layout);
        Check(layoutPages >= 2, "DOC_UI layout pages", layoutPages.ToString());
        if (layoutPages >= 2)
        {
            typeof(DocEditor).GetField("_scroll", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(doc, 1123);
            doc.Refresh(); Application.DoEvents();
            Shot(Path.Combine(dir, "m24-doc-page2.png"));
        }

        // Excel：自动筛选 + 隐藏行
        newDoc.Invoke(_form, new object[] { EditorKind.Sheet });
        Application.DoEvents();
        var sheet = (SheetEditor)Active;
        var sh = sheet.CurrentSheet;
        sh.SetRaw(0, 0, "区域"); sh.SetRaw(0, 1, "销售额"); sh.SetRaw(0, 2, "负责人");
        sh.SetRaw(1, 0, "华东"); sh.SetRaw(1, 1, "1200"); sh.SetRaw(1, 2, "王敏");
        sh.SetRaw(2, 0, "华南"); sh.SetRaw(2, 1, "980"); sh.SetRaw(2, 2, "李强");
        sh.SetRaw(3, 0, "华北"); sh.SetRaw(3, 1, "760"); sh.SetRaw(3, 2, "赵磊");
        sh.SetRaw(4, 0, "华东"); sh.SetRaw(4, 1, "1430"); sh.SetRaw(4, 2, "陈静");
        sh.SetRaw(5, 0, "西南"); sh.SetRaw(5, 1, "890"); sh.SetRaw(5, 2, "周雪");
        var f = new SheetFilter { R1 = 0, C1 = 0, R2 = 5, C2 = 2, Column = 0 };
        f.Allowed.Add("华东"); f.Allowed.Add("华南");
        sh.Filter = f;
        buildRibbon.Invoke(_form, new object[] { 3 });
        sheet.Invalidate(); sheet.Refresh(); Application.DoEvents();
        Shot(Path.Combine(dir, "m24-sheet-filter.png"));
        Check(sh.VisibleRowCount == 3, "SHEET_UI visible rows", sh.VisibleRowCount.ToString());

        // PPT：可编辑表格
        newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        var slide = (SlideEditor)Active;
        string[] cells = { "季度", "收入", "同比", "Q1", "320万", "18%", "Q2", "410万", "25%", "Q3", "455万", "31%" };
        slide.AddTable(4, 3, cells);
        buildRibbon.Invoke(_form, new object[] { 2 });
        slide.Invalidate(); slide.Refresh(); Application.DoEvents();
        Shot(Path.Combine(dir, "m24-ppt-table.png"));
        var table = slide.SelectedElement;
        Check(table != null && table.Kind == ShKind.Table && table.TableCell(2, 1) == "410万", "PPT_UI table", table == null ? "null" : table.TableCell(2, 1));

        _form.Hide();
        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
        Environment.Exit(_fail == 0 ? 0 : 2);
    }

    private static void Shot(string path)
    {
        using (var bmp = new Bitmap(_form.Width, _form.Height))
        {
            _form.DrawToBitmap(bmp, new Rectangle(0, 0, _form.Width, _form.Height));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
    }
}

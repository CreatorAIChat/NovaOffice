using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class M23UiProbe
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
        string dir = "E:\\NovaOffice\\docs\\m23-probe";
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

        // Word：样式 + 修订 + 分节
        newDoc.Invoke(_form, new object[] { EditorKind.Doc });
        Application.DoEvents();
        var doc = (DocEditor)Active;
        doc.Model.Paras.Clear();
        var p1 = new DPara();
        p1.StyleName = "标题 1";
        p1.Runs.Add(new DRun { Text = "NOVA 1.10 修订与样式", Size = 22, Bold = true, Color = Color.FromArgb(24, 26, 30) });
        doc.Model.Paras.Add(p1);
        var p2 = new DPara();
        p2.Runs.Add(new DRun { Text = "这是普通正文，", Size = 11 });
        p2.Runs.Add(new DRun { Text = "新增内容", Size = 11, Revision = RevisionKind.Insert, Color = Color.FromArgb(40, 110, 220), Underline = true });
        p2.Runs.Add(new DRun { Text = "，以及被删除内容。", Size = 11, Revision = RevisionKind.Delete, Color = Color.FromArgb(200, 60, 70), Strike = true });
        doc.Model.Paras.Add(p2);
        doc.Model.InsertSectionBreak(doc.Model.Length);
        doc.Model.Sections[0].HeaderText = "NOVA 第一节";
        if (doc.Model.Sections.Count > 1) doc.Model.Sections[1].HeaderText = "NOVA 第二节 · 横向";
        doc.Model.Sections[1].Landscape = true;
        buildRibbon.Invoke(_form, new object[] { 4 });
        typeof(DocEditor).GetField("_layoutDirty", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(doc, true);
        doc.Invalidate();
        doc.Refresh();
        Application.DoEvents();
        Shot(Path.Combine(dir, "m23-doc-review.png"));
        buildRibbon.Invoke(_form, new object[] { 1 });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m23-doc-styles.png"));
        buildRibbon.Invoke(_form, new object[] { 2 });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m23-doc-sections.png"));
        Check(doc.Model.RevisionCount >= 2 && doc.Model.Sections.Count >= 2 && doc.Model.Styles.Count >= 6,
            "DOC_UI", "rev=" + doc.Model.RevisionCount + " sec=" + doc.Model.Sections.Count + " styles=" + doc.Model.Styles.Count);
        string docPath = Path.Combine(dir, "m23-doc.docx");
        doc.SaveTo(docPath);
        var doc2 = (DocEditor)Active;
        Check(new FileInfo(docPath).Length > 1000, "DOC_SAVE", new FileInfo(docPath).Length.ToString());

        // Excel：透视表
        newDoc.Invoke(_form, new object[] { EditorKind.Sheet });
        Application.DoEvents();
        var sheet = (SheetEditor)Active;
        var sh = sheet.CurrentSheet;
        sh.SetRaw(0, 0, "地区"); sh.SetRaw(0, 1, "产品"); sh.SetRaw(0, 2, "金额");
        sh.SetRaw(1, 0, "华东"); sh.SetRaw(1, 1, "A"); sh.SetRaw(1, 2, "100");
        sh.SetRaw(2, 0, "华东"); sh.SetRaw(2, 1, "B"); sh.SetRaw(2, 2, "50");
        sh.SetRaw(3, 0, "华南"); sh.SetRaw(3, 1, "A"); sh.SetRaw(3, 2, "80");
        sh.SetRaw(4, 0, "华南"); sh.SetRaw(4, 1, "B"); sh.SetRaw(4, 2, "120");
        sheet.AddPivot(new SheetPivot
        {
            Title = "地区 × 产品 汇总", R1 = 0, C1 = 0, R2 = 4, C2 = 2,
            RowField = 0, ColField = 1, ValueField = 2, Agg = PivotAgg.Sum,
            AnchorRow = 7, AnchorCol = 4, Width = 640, Height = 320
        });
        buildRibbon.Invoke(_form, new object[] { 3 });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m23-pivot.png"));
        Check(sheet.PivotCount == 1 && sheet.ActivePivot != null, "PIVOT_UI", sheet.ActivePivot == null ? "none" : sheet.ActivePivot.Title);
        string xlsx = Path.Combine(dir, "m23-pivot.xlsx");
        sheet.SaveTo(xlsx);
        newDoc.Invoke(_form, new object[] { EditorKind.Sheet });
        Application.DoEvents();
        var sheet2 = (SheetEditor)Active;
        sheet2.LoadFile(xlsx);
        Check(sheet2.PivotCount == 1, "PIVOT_REOPEN_UI", sheet2.PivotCount.ToString());

        // PPT：SmartArt + 母版
        newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        var slide = (SlideEditor)Active;
        slide.AddSmartArt(SmartLayoutKind.Process, new[] { "调研", "设计", "开发", "交付" }, Color.FromArgb(64, 132, 255));
        slide.ApplyMasterPlaceholders();
        buildRibbon.Invoke(_form, new object[] { 3 });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m23-smartart-master.png"));
        Check(slide.CurrentPage.Elements.Count >= 6 && slide.PlaceholderCount == 3, "PPT_UI",
            slide.CurrentPage.Elements.Count + " shapes / " + slide.PlaceholderCount + " ph");
        string pptx = Path.Combine(dir, "m23-smartart.pptx");
        slide.SaveTo(pptx);
        newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        var slide2 = (SlideEditor)Active;
        slide2.LoadFile(pptx);
        Check(slide2.Master.Placeholders.Count == 4 && slide2.PlaceholderCount == 3, "PPT_REOPEN_UI",
            slide2.Master.Placeholders.Count + " master / " + slide2.PlaceholderCount + " ph");

        Console.WriteLine("M23 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }

    private static void Shot(string path)
    {
        Application.DoEvents();
        using (var b = new Bitmap(_form.Width, _form.Height))
        {
            _form.DrawToBitmap(b, new Rectangle(0, 0, b.Width, b.Height));
            b.Save(path);
        }
    }
}


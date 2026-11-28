using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Mail;
using NovaOffice.Sheet;
using NovaOffice.Slide;
using NovaOffice.UI;

public static class M28DialogProbe
{
    private static int _fail;
    private static string _dir;

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
        if (!ok) _fail++;
    }

    private static Form Make(Type type, params object[] args)
    {
        foreach (var c in type.GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic))
        {
            if (c.GetParameters().Length != args.Length) continue;
            return (Form)c.Invoke(args);
        }
        throw new MissingMethodException(type.Name);
    }

    private static Panel BodyOf(Form f)
    {
        foreach (Control c in f.Controls) if (c is Panel) return (Panel)c;
        return null;
    }

    private static Button CloseOf(Form f)
    {
        foreach (Control c in f.Controls) if (c is Button && ((Button)c).Text == "×") return (Button)c;
        return null;
    }

    private static int CountPrimary(Control parent)
    {
        int n = 0;
        foreach (Control c in parent.Controls)
        {
            if (c is Button && c.BackColor == Theme.Accent) n++;
            n += CountPrimary(c);
        }
        return n;
    }

    private static void Shot(Form f, string name)
    {
        using (var bmp = new Bitmap(f.Width, f.Height))
        {
            f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
            bmp.Save(Path.Combine(_dir, name + ".png"), System.Drawing.Imaging.ImageFormat.Png);
        }
    }

    private static void Test(string name, Form f, bool resizable)
    {
        var body = BodyOf(f);
        var close = CloseOf(f);
        bool ok = f is NovaDialogForm && f.FormBorderStyle == FormBorderStyle.None && body != null && close != null;
        Check(ok, name + " themed chrome", body == null ? "no body" : body.Width + "x" + body.Height);
        if (resizable)
            Check(f.MinimumSize.Width > 0 && f.MinimumSize.Height > 0, name + " resize limits", f.MinimumSize.Width + "x" + f.MinimumSize.Height);
        f.Show();
        Application.DoEvents();
        int primary = CountPrimary(body);
        Check(primary >= 1, name + " primary action", primary.ToString());
        Shot(f, name);
        f.Close();
    }

    public static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        _dir = args.Length > 0 ? args[0] : "docs\\m28-probe";
        Directory.CreateDirectory(_dir);

        Test("m28-chart", Make(typeof(ChartForm), "A1:B6", SheetChartKind.Column, "月度销量", true), false);
        Test("m28-cell-comment", Make(typeof(CellCommentForm), "B2", "第一季度目标已确认。", "NOVA"), false);
        Test("m28-conditional", Make(typeof(ConditionalForm), null, "A1:C8"), false);
        Test("m28-doc-section", new DocSectionForm(0, 2, new DocSection()), false);
        Test("m28-text-prompt", Make(typeof(TextPromptForm), "对象文字", "输入形状文字", "NOVA Office", false), false);
        Test("m28-prompt", Make(typeof(PromptForm), "新建工作表", "工作表名称", "Sheet2", "名称不能与现有工作表重复。"), false);
        Test("m28-smartart", Make(typeof(SmartArtForm), SmartLayoutKind.List, "调研\n设计\n开发\n验收", Color.FromArgb(0, 208, 156)), false);
        Test("m28-validation", Make(typeof(ValidationForm), "D5", null), false);
        Test("m28-pivot", Make(typeof(PivotForm), "A1:C12", new string[] { "地区", "产品", "金额" }, new SheetPivot { C1 = 0, C2 = 2, RowField = 0, ColField = 1, ValueField = 2 }), false);
        Test("m28-ppt-chart", Make(typeof(PptChartForm), (object)null), false);
        Test("m28-doc-style", new DocStyleForm(new List<DocStyle> { new DocStyle { Name = "正文" }, new DocStyle { Name = "标题 1" } }, "正文"), false);
        Test("m28-filter", Make(typeof(FilterForm), new SheetModel(), 0, 0, 8, 2, 0), false);
        Test("m28-slide-master", new SlideMasterForm(SlideMaster.CreateDefault()), false);
        Test("m28-page-chrome", Make(typeof(PageChromeForm), "NOVA 项目周报", "第 {page} / {pages} 页", true), false);
        Test("m28-find-replace", new FindReplaceForm(true), false);
        Test("m28-smtp", new SmtpForm(null), false);
        Test("m28-animation", Make(typeof(AnimationForm), new SlidePage()), true);
        Test("m28-comments", new CommentsForm(new DocEditor()), true);
        Test("m28-notes", new NotesForm(new SlideEditor { Size = new Size(900, 600) }), true);
        Test("m28-ppt-table", Make(typeof(PptTableForm), 4, 3, new string[] { "季度", "收入", "增长", "Q1", "120", "8%", "Q2", "135", "12%", "Q3", "150", "11%" }), true);

        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILURES " + _fail));
        return _fail == 0 ? 0 : 2;
    }
}

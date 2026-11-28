using System;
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

public static class M30ScaleProbe
{
    private static int _fail;
    private static string _dir;
    private static string _tag = "150";

    private static Form Make(Type type, params object[] args)
    {
        foreach (var c in type.GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic))
            if (c.GetParameters().Length == args.Length) return (Form)c.Invoke(args);
        throw new MissingMethodException(type.Name);
    }

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
        if (!ok) _fail++;
    }

    private static bool Inside(Control parent)
    {
        bool ok = true;
        foreach (Control c in parent.Controls)
        {
            if (c.Left < 0 || c.Top < 0 || c.Right > parent.ClientSize.Width + 1 || c.Bottom > parent.ClientSize.Height + 1)
            {
                Console.WriteLine("  OUTSIDE " + c.GetType().Name + " " + (c.Text ?? "") + " " + c.Bounds + " in " + parent.ClientSize);
                ok = false;
            }
            if (!Inside(c)) ok = false;
        }
        return ok;
    }

    private static bool HasPrimary(Control parent)
    {
        foreach (Control c in parent.Controls)
        {
            if (c is Button && c.BackColor == Theme.Accent) return true;
            if (HasPrimary(c)) return true;
        }
        return false;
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
        if (_tag != "150") name = name.Replace("-150", "-" + _tag);
        Console.WriteLine("BEGIN " + name);
        Console.Out.Flush();
        try
        {
            f.Show();
            Application.DoEvents();
            var body = NovaBody(f);
            Check(body != null && Inside(body), name + " all controls inside body", body == null ? "no body" : body.Width + "x" + body.Height);
            Check(body != null && HasPrimary(body), name + " primary action visible", null);
            Check(f.Width > body.Width && f.Height > body.Height, name + " header scaled", f.Width + "x" + f.Height);
            if (resizable)
            {
                Check(f.MinimumSize.Width > 0 && f.MinimumSize.Height > 0 &&
                      f.MinimumSize.Width <= f.Width && f.MinimumSize.Height <= f.Height,
                      name + " min size scaled", f.MinimumSize.Width + "x" + f.MinimumSize.Height);
                var full = f.Size;
                f.Size = f.MinimumSize;
                Application.DoEvents();
                var minBody = NovaBody(f);
                Check(minBody != null && Inside(minBody), name + " layout holds at min size",
                      minBody == null ? "no body" : minBody.Width + "x" + minBody.Height);
                f.Size = full;
                Application.DoEvents();
            }
            Shot(f, name);
        }
        catch (Exception ex)
        {
            Check(false, name + " exception", ex.GetType().Name + ": " + ex.Message);
        }
        finally { f.Close(); }
    }

    private static Panel NovaBody(Form f)
    {
        foreach (Control c in f.Controls) if (c is Panel) return (Panel)c;
        return null;
    }

    public static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        _dir = args.Length > 0 ? args[0] : "docs\\m30-probe";
        Directory.CreateDirectory(_dir);
        float factor = args.Length > 1 ? float.Parse(args[1], System.Globalization.CultureInfo.InvariantCulture) : 1.5f;
        _tag = args.Length > 2 ? args[2] : "150";
        float old = UiScale.Factor;
        UiScale.Set(factor);
        try
        {
            Test("m30-chart-150", Make(typeof(ChartForm), "A1:B6", SheetChartKind.Column, "月度销量", true), false);
            Test("m30-cell-comment-150", Make(typeof(CellCommentForm), "B2", "第一季度目标已确认。", "NOVA"), false);
            Test("m30-conditional-150", Make(typeof(ConditionalForm), null, "A1:C8"), false);
            Test("m30-doc-section-150", new DocSectionForm(0, 2, new DocSection()), false);
            Test("m30-text-prompt-150", Make(typeof(TextPromptForm), "对象文字", "输入形状文字", "NOVA Office", false), false);
            Test("m30-prompt-150", Make(typeof(PromptForm), "新建工作表", "工作表名称", "Sheet2", "名称不能与现有工作表重复。"), false);
            Test("m30-smartart-150", Make(typeof(SmartArtForm), SmartLayoutKind.List, "调研\n设计\n开发\n验收", Color.FromArgb(0, 208, 156)), false);
            Test("m30-validation-150", Make(typeof(ValidationForm), "D5", null), false);
            Test("m30-pivot-150", Make(typeof(PivotForm), "A1:C12", new string[] { "地区", "产品", "金额" }, new SheetPivot { C1 = 0, C2 = 2, RowField = 0, ColField = 1, ValueField = 2 }), false);
            Test("m30-ppt-chart-150", Make(typeof(PptChartForm), (object)null), false);
            Test("m30-doc-style-150", new DocStyleForm(new System.Collections.Generic.List<DocStyle> { new DocStyle { Name = "正文" }, new DocStyle { Name = "标题 1" } }, "正文"), false);
            Test("m30-filter-150", Make(typeof(FilterForm), new SheetModel(), 0, 0, 8, 2, 0), false);
            Test("m30-slide-master-150", new SlideMasterForm(SlideMaster.CreateDefault()), false);
            Test("m30-page-chrome-150", Make(typeof(PageChromeForm), "NOVA 项目周报", "第 {page} / {pages} 页", true), false);
            Test("m30-find-replace-150", new FindReplaceForm(true), false);
            Test("m30-smtp-150", new SmtpForm(null), false);
            Test("m30-animation-150", Make(typeof(AnimationForm), new SlidePage()), true);
            Test("m30-comments-150", new CommentsForm(new DocEditor()), true);
            Test("m30-notes-150", new NotesForm(new SlideEditor { Size = new Size(900, 600) }), true);
            Test("m30-ppt-table-150", Make(typeof(PptTableForm), 4, 3, new string[] { "季度", "收入", "增长", "Q1", "120", "8%", "Q2", "135", "12%", "Q3", "150", "11%" }), true);
            Test("m30-image-size-150", Make(typeof(PptImageSizeForm), 480f, 320f), false);
            Test("m30-image-crop-150", Make(typeof(PptImageCropForm), 0f, 0f, 0f, 0f), false);
            var img = new Bitmap(320, 180);
            using (var g = Graphics.FromImage(img)) g.Clear(Color.RoyalBlue);
            Test("m30-effects-150", Make(typeof(PptImageEffectsForm), img, new ImageEffectSettings { BorderColor = Color.Red, BorderWidth = 5 }), false);
            var msg = NovaMessageBox.Create("「季度报告」有未保存的修改。\n\n是否保存？", "NOVA OFFICE",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            Test("m30-msg-150", msg, false);
        }
        finally { UiScale.Set(old); }
        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILURES " + _fail));
        return _fail == 0 ? 0 : 2;
    }
}

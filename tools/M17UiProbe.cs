using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Slide;

internal static class M17UiProbe
{
    private static int _fail;
    private static MethodInfo _newDoc;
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
        string dir = "E:\\NovaOffice\\docs\\m17-probe";
        Directory.CreateDirectory(dir);
        _form = new MainForm();
        _form.ClientSize = new Size(1360, 860);
        _form.ShowInTaskbar = false;
        _form.Location = new Point(-4000, 0);
        _form.Show();
        Application.DoEvents();

        _newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

        _newDoc.Invoke(_form, new object[] { EditorKind.Sheet });
        Application.DoEvents();
        var sheet = Active;
        try
        {
            sheet.LoadFile("E:\\NovaOffice\\docs\\m15-probe\\m15-chart.xlsx");
            Application.DoEvents();
            Shot(Path.Combine(dir, "m17-sheet-chart.png"));
            Check(sheet.StatusInfo.Length > 0, "SHEET_CHART_UI", sheet.StatusInfo);
            sheet.SaveTo(Path.Combine(dir, "m17-sheet-chart.xlsx"));
        }
        catch (Exception ex) { _fail++; Console.WriteLine("FAIL SHEET_CHART_UI :: " + ex.Message); }

        _newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        var slide = (SlideEditor)Active;
        slide.AddTextBox();
        var te = slide.SelectedElement;
        te.Text = "NOVA 图表与动画";
        te.X = 80; te.Y = 40; te.W = 900; te.H = 90;
        te.FontSize = 40; te.Bold = true;
        slide.AddChart(PptChartKind.Column, "季度销售", true,
            new List<string> { "Q1", "Q2", "Q3", "Q4" }, new List<double> { 128, 156, 142, 188 });
        slide.SetAnimations(new List<SlideAnim>
        {
            new SlideAnim { Element = 0, Effect = AnimEffect.Fade, DelayMs = 0, DurationMs = 600 },
            new SlideAnim { Element = 1, Effect = AnimEffect.Zoom, DelayMs = 700, DurationMs = 700 }
        });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m17-ppt-chart.png"));
        Check(slide.AnimationCount == 2, "PPT_ANIM_UI", slide.AnimationCount.ToString());
        string path = Path.Combine(dir, "m17-ppt-chart.pptx");
        slide.SaveTo(path);
        Check(new FileInfo(path).Length > 1000, "PPT_SAVE", new FileInfo(path).Length.ToString());

        _newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        var fresh = (SlideEditor)Active;
        fresh.LoadFile(path);
        Application.DoEvents();
        Shot(Path.Combine(dir, "m17-ppt-reopen.png"));
        Check(fresh.CurrentPage.Elements.Count >= 2 && fresh.AnimationCount == 2, "PPT_REOPEN", fresh.StatusInfo);

        Console.WriteLine("M17 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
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

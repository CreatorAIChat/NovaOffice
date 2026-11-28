using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.Sheet;
using NovaOffice.Slide;
using NovaOffice.UI;

internal static class M18DialogShot
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m18-probe";
        Directory.CreateDirectory(dir);

        var page = new SlidePage();
        page.Elements.Add(new ShEle { Kind = ShKind.Text, Text = "标题" });
        var chart = new ShEle { Kind = ShKind.Chart, ChartTitle = "季度销售", ChartKind = PptChartKind.Column };
        chart.ChartCats.AddRange(new[] { "Q1", "Q2", "Q3" });
        chart.ChartVals.AddRange(new[] { 10.0, 20.0, 15.0 });
        page.Elements.Add(chart);

        Shot(New(typeof(PptChartForm), new object[] { null }), Path.Combine(dir, "m18-ppt-chart-dialog.png"), 560, 460);
        Shot(New(typeof(AnimationForm), new object[] { page }), Path.Combine(dir, "m18-animation-dialog.png"), 720, 500);
        Shot(New(typeof(ChartForm), new object[] { "A1:B4", SheetChartKind.Column, "季度销售", true }),
            Path.Combine(dir, "m18-sheet-chart-dialog.png"), 460, 260);
        Console.WriteLine("M18 DIALOG SHOTS DONE");
        Environment.Exit(0);
    }

    private static Form New(Type t, object[] args)
    {
        var ctor = t.GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic)[0];
        return (Form)ctor.Invoke(args);
    }

    private static void Shot(Form f, string path, int w, int h)
    {
        f.StartPosition = FormStartPosition.Manual;
        f.Location = new Point(-4000, 0);
        f.ShowInTaskbar = false;
        f.Show();
        Application.DoEvents();
        using (var b = new Bitmap(w, h))
        {
            f.DrawToBitmap(b, new Rectangle(0, 0, w, h));
            b.Save(path);
        }
        f.Hide();
        f.Dispose();
    }
}

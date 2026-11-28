using System;
using System.Diagnostics;
using System.IO;
using NovaOffice.Sheet;

internal static class M15Probe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void Main()
    {
        string dir = "E:\\NovaOffice\\docs\\m15-probe";
        Directory.CreateDirectory(dir);
        var wb = Workbook.CreateBlank();
        var sh = wb.Current;
        sh.Charts.Add(new SheetChart
        {
            Kind = SheetChartKind.Column, Title = "季度销售", R1 = 0, C1 = 0, R2 = 2, C2 = 1,
            AnchorRow = 0, AnchorCol = 6, Width = 520, Height = 320, ShowLegend = true
        });
        sh.Charts.Add(new SheetChart
        {
            Kind = SheetChartKind.Pie, Title = "金额占比", R1 = 0, C1 = 0, R2 = 3, C2 = 3,
            AnchorRow = 14, AnchorCol = 6, Width = 420, Height = 280
        });
        string path = Path.Combine(dir, "m15-chart.xlsx");
        XlsxIO.Save(wb, path);
        var back = XlsxIO.Load(path);
        Check(back.Current.Charts.Count == 2, "CHART_COUNT", back.Current.Charts.Count.ToString());
        if (back.Current.Charts.Count > 0)
        {
            var c = back.Current.Charts[0];
            Check(c.Kind == SheetChartKind.Column && c.Title == "季度销售" && c.R1 == 1 && c.C1 == 0 && c.R2 == 2 && c.C2 == 1,
                "CHART_META", c.KindName + " " + c.Title + " " + c.RangeRef);
            Check(c.Width >= 500 && c.Height >= 300 && c.AnchorCol == 6, "CHART_ANCHOR", c.Width + "x" + c.Height + " @" + c.AnchorRow + "," + c.AnchorCol);
            var d = ChartRender.Extract(back.Current, c, new CalcEngine(back));
            Check(d.Categories.Count == 2 && d.Values.Count == 2, "CHART_DATA", d.Categories.Count + " cat / " + d.Values.Count + " val");
        }

        var wb2 = Workbook.CreateBlank();
        var sh2 = wb2.Current;
        var kinds = new[] { SheetChartKind.Column, SheetChartKind.Bar, SheetChartKind.Line, SheetChartKind.Pie, SheetChartKind.Area };
        for (int i = 0; i < kinds.Length; i++)
            sh2.Charts.Add(new SheetChart
            {
                Kind = kinds[i], Title = kinds[i].ToString(), R1 = 0, C1 = 0, R2 = 3, C2 = 3,
                AnchorRow = i * 13, AnchorCol = 6, Width = 460, Height = 280
            });
        string all = Path.Combine(dir, "m15-chart-kinds.xlsx");
        XlsxIO.Save(wb2, all);
        var back2 = XlsxIO.Load(all);
        Check(back2.Current.Charts.Count == 5, "CHART_KINDS_COUNT", back2.Current.Charts.Count.ToString());
        Console.WriteLine("M15 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}


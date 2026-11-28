using System;
using System.IO;
using NovaOffice.Sheet;

internal static class M21PivotProbe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void Main()
    {
        string dir = "E:\\NovaOffice\\docs\\m21-probe";
        Directory.CreateDirectory(dir);
        var wb = Workbook.CreateEmpty();
        var sh = wb.Current;
        sh.SetRaw(0, 0, "地区"); sh.SetRaw(0, 1, "产品"); sh.SetRaw(0, 2, "金额");
        sh.SetRaw(1, 0, "华东"); sh.SetRaw(1, 1, "A"); sh.SetRaw(1, 2, "100");
        sh.SetRaw(2, 0, "华东"); sh.SetRaw(2, 1, "B"); sh.SetRaw(2, 2, "50");
        sh.SetRaw(3, 0, "华南"); sh.SetRaw(3, 1, "A"); sh.SetRaw(3, 2, "80");
        sh.SetRaw(4, 0, "华南"); sh.SetRaw(4, 1, "B"); sh.SetRaw(4, 2, "120");
        var calc = new CalcEngine(wb);
        var p = new SheetPivot
        {
            Title = "地区产品汇总", R1 = 0, C1 = 0, R2 = 4, C2 = 2,
            RowField = 0, ColField = 1, ValueField = 2, Agg = PivotAgg.Sum,
            AnchorRow = 6, AnchorCol = 4, Width = 600, Height = 360
        };
        sh.Pivots.Add(p);
        var r = PivotRender.Build(sh, p, calc);
        Check(r.RowKeys.Count == 2 && r.ColKeys.Count == 2, "PIVOT_AXES", r.RowKeys.Count + " rows / " + r.ColKeys.Count + " cols");
        Check(r.Values.ContainsKey("华东\u0001A") && Math.Abs(r.Values["华东\u0001A"] - 100) < 0.01,
            "PIVOT_CELL", "华东/A=" + (r.Values.ContainsKey("华东\u0001A") ? r.Values["华东\u0001A"].ToString() : "missing"));
        Check(Math.Abs(r.Values["华南\u0001B"] - 120) < 0.01, "PIVOT_CELL2", "华南/B=" + r.Values["华南\u0001B"]);

        string path = Path.Combine(dir, "m21-pivot.xlsx");
        XlsxIO.Save(wb, path);
        var back = XlsxIO.Load(path);
        var bp = back.Current.Pivots.Count == 1 ? back.Current.Pivots[0] : null;
        Check(bp != null, "PIVOT_ROUNDTRIP", back.Current.Pivots.Count.ToString());
        if (bp != null)
        {
            Check(bp.Title == "地区产品汇总" && bp.RowField == 0 && bp.ColField == 1 && bp.ValueField == 2 && bp.Agg == PivotAgg.Sum,
                "PIVOT_FIELDS", bp.Title + " " + bp.RowField + "/" + bp.ColField + "/" + bp.ValueField + " " + bp.Agg);
            Check(bp.Width == 600 && bp.Height == 360 && bp.AnchorRow == 6 && bp.AnchorCol == 4,
                "PIVOT_GEOM", bp.AnchorRow + "," + bp.AnchorCol + " " + bp.Width + "x" + bp.Height);
            var r2 = PivotRender.Build(back.Current, bp, new CalcEngine(back));
            Check(r2.RowKeys.Count == 2 && Math.Abs(r2.Values["华东\u0001B"] - 50) < 0.01, "PIVOT_RECALC", "rows=" + r2.RowKeys.Count);
        }

        var avg = new SheetPivot { R1 = 0, C1 = 0, R2 = 4, C2 = 2, RowField = 0, ColField = -1, ValueField = 2, Agg = PivotAgg.Average };
        var ra = PivotRender.Build(sh, avg, calc);
        Check(Math.Abs(ra.Values["华东\u0001值"] - 75) < 0.01, "PIVOT_AVG", ra.Values["华东\u0001值"].ToString());

        Console.WriteLine("M21 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}

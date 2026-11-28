using System;
using System.IO;
using NovaOffice.Sheet;

internal static class M14Probe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void Main()
    {
        var wb = new Workbook();
        var sh = wb.Current;
        sh.Validations.Add(new SheetValidation
        {
            R1 = 0, C1 = 0, R2 = 0, C2 = 0, Kind = ValidationKind.Whole, Op = ValidationOp.Between,
            Value1 = "1", Value2 = "10"
        });
        Check(sh.Validations[0].Check("5") == "", "WHOLE_PASS", "5 在 1..10");
        Check(sh.Validations[0].Check("11").Length > 0, "WHOLE_REJECT", sh.Validations[0].Check("11"));
        Check(sh.Validations[0].Check("5.5").Length > 0, "WHOLE_DECIMAL", sh.Validations[0].Check("5.5"));
        sh.Validations[0].Kind = ValidationKind.Decimal;
        Check(sh.Validations[0].Check("5.5") == "", "DECIMAL_PASS", "5.5");
        sh.Validations[0].Kind = ValidationKind.Date;
        sh.Validations[0].Value1 = "2026-01-01";
        sh.Validations[0].Value2 = "2026-12-31";
        Check(sh.Validations[0].Check("2026-06-01") == "", "DATE_PASS", "2026-06-01");
        Check(sh.Validations[0].Check("2025-01-01").Length > 0, "DATE_REJECT", sh.Validations[0].Check("2025-01-01"));
        sh.Validations[0].Kind = ValidationKind.TextLength;
        sh.Validations[0].Op = ValidationOp.Less;
        sh.Validations[0].Value1 = "6";
        Check(sh.Validations[0].Check("12345") == "", "LEN_PASS", "5 < 6");
        Check(sh.Validations[0].Check("123456").Length > 0, "LEN_REJECT", sh.Validations[0].Check("123456"));
        sh.SetRaw(0, 0, "5");
        string path = "E:\\NovaOffice\\docs\\m14-probe\\m14-validation.xlsx";
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        XlsxIO.Save(wb, path);
        var back = XlsxIO.Load(path);
        var v = back.Current.ValidationAt(0, 0);
        Check(v != null && v.Kind == ValidationKind.TextLength && v.Op == ValidationOp.Less && v.Value1 == "6",
            "XLSX_ROUNDTRIP", v == null ? "null" : v.Description);
        Console.WriteLine("M14 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}

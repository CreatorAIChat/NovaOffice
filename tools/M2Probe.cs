using System;
using NovaOffice.Sheet;

public static class M2Probe
{
    static int fail = 0;

    static void Check(string name, object actual, string expected)
    {
        string s = Conv(actual);
        if (s == expected) Console.WriteLine("PASS " + name + " = " + s);
        else { fail++; Console.WriteLine("FAIL " + name + " expected [" + expected + "] got [" + s + "]"); }
    }

    static string Conv(object o)
    {
        if (o is double) return SheetUtil.Number((double)o, 0);
        if (o == null) return "";
        return o.ToString();
    }

    public static int Main()
    {
        var wb = Workbook.CreateEmpty();
        var sh = wb.Current;
        sh.SetRaw(0, 0, "10");
        sh.SetRaw(1, 0, "20");
        sh.SetRaw(2, 0, "30");
        sh.SetRaw(0, 1, "Apple");
        sh.SetRaw(1, 1, "Banana");
        sh.SetRaw(2, 1, "Cherry");
        sh.SetRaw(0, 2, "3");
        sh.SetRaw(1, 2, "5");
        sh.SetRaw(2, 2, "7");
        var eng = new CalcEngine(wb);

        Check("VLOOKUP exact", eng.EvalFormula(sh, "VLOOKUP(\"Banana\",B1:C3,2,FALSE)"), "5");
        Check("VLOOKUP approx", eng.EvalFormula(sh, "VLOOKUP(25,A1:C3,1,TRUE)"), "20");
        Check("HLOOKUP", eng.EvalFormula(sh, "HLOOKUP(3,B1:C3,3,FALSE)"), "7");
        Check("INDEX", eng.EvalFormula(sh, "INDEX(A1:C3,3,1)"), "30");
        Check("MATCH", eng.EvalFormula(sh, "MATCH(\"Cherry\",B1:B3,0)"), "3");
        Check("COUNTIF", eng.EvalFormula(sh, "COUNTIF(A1:A3,\">=20\")"), "2");
        Check("SUMIF", eng.EvalFormula(sh, "SUMIF(A1:A3,\">=20\",C1:C3)"), "12");
        Check("ROUNDUP", eng.EvalFormula(sh, "ROUNDUP(2.11,1)"), "2.2");
        Check("ROUNDDOWN", eng.EvalFormula(sh, "ROUNDDOWN(-2.19,1)"), "-2.1");
        Check("MOD", eng.EvalFormula(sh, "MOD(7,3)"), "1");
        Check("AND", eng.EvalFormula(sh, "AND(1,0)"), "0");
        Check("IFERROR", eng.EvalFormula(sh, "IFERROR(1/0,\"safe\")"), "safe");
        Check("FIND", eng.EvalFormula(sh, "FIND(\"an\",\"Banana\")"), "2");
        Check("SEARCH", eng.EvalFormula(sh, "SEARCH(\"AN\",\"Banana\")"), "2");
        Check("SUBSTITUTE", eng.EvalFormula(sh, "SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)"), "a-b+c");
        Check("DATE", eng.EvalFormula(sh, "YEAR(DATE(2024,2,29))"), "2024");
        Check("MEDIAN", eng.EvalFormula(sh, "MEDIAN(1,9,5)"), "5");
        Check("LARGE", eng.EvalFormula(sh, "LARGE(A1:A3,2)"), "20");

        // 合并单元格模型
        sh.SetRaw(5, 0, "合并标题");
        sh.SetRaw(5, 1, "会被清空");
        var m = sh.MergeCells(5, 0, 7, 2);
        Check("merge ref", m == null ? "null" : m.Ref, "A6:C8");
        Check("merge covered", sh.IsCovered(6, 1) ? "1" : "0", "1");
        Check("merge anchor raw", sh.Peek(5, 0).Raw, "合并标题");
        Check("merge other raw", sh.Peek(5, 1) == null ? "" : sh.Peek(5, 1).Raw, "");
        sh.InsertRow(0);
        Check("merge after insert row", sh.MergeAt(6, 0).Ref, "A7:C9");
        sh.FreezeRows = 2; sh.FreezeCols = 1;

        var bytes = XlsxIO.ToBytes(wb);
        var wb2 = XlsxIO.FromBytes(bytes);
        var sh2 = wb2.Current;
        Check("xlsx merge", sh2.Merges.Count > 0 ? sh2.Merges[0].Ref : "none", "A7:C9");
        Check("xlsx freeze rows", sh2.FreezeRows.ToString(), "2");
        Check("xlsx freeze cols", sh2.FreezeCols.ToString(), "1");
        Check("xlsx merged value", sh2.Peek(6, 0).Raw, "合并标题");

        Console.WriteLine("FAILCOUNT=" + fail);
        return fail == 0 ? 0 : 1;
    }
}

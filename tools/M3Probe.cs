using System;
using System.IO;
using System.IO.Packaging;
using System.Text;
using NovaOffice.Doc;

namespace NovaOffice.Tools
{
    static class M3Probe
    {
        static int fails = 0;

        static void Check(bool ok, string name, string detail = "")
        {
            Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail.Length > 0 ? "  [" + detail + "]" : ""));
            if (!ok) fails++;
        }

        static void Main()
        {
            var model = new DocModel { Title = "M3表格测试" };
            var p1 = new DPara();
            p1.Runs.Add(new DRun { Text = "季度经营数据", Size = 18f, Bold = true });
            model.Paras.Add(p1);

            var t = new DTable(3, 4);
            t.Set(0, 0, "区域"); t.Set(0, 1, "收入"); t.Set(0, 2, "成本"); t.Set(0, 3, "利润");
            t.Set(1, 0, "华南"); t.Set(1, 1, "1280"); t.Set(1, 2, "760"); t.Set(1, 3, "520");
            t.Set(2, 0, "华东"); t.Set(2, 1, "960"); t.Set(2, 2, "610"); t.Set(2, 3, "350");
            model.Paras.Add(new DPara { Table = t, SpaceAfter = 10f });
            var p2 = new DPara();
            p2.Runs.Add(new DRun { Text = "以上为不含税口径。" });
            model.Paras.Add(p2);

            byte[] bytes = DocxIO.ToBytes(model);
            Check(bytes.Length > 2000, "DOCX 生成", bytes.Length + " bytes");

            var back = DocxIO.FromBytes(bytes);
            int tables = 0;
            DTable rt = null;
            foreach (var p in back.Paras) if (p.Table != null) { tables++; rt = p.Table; }
            Check(tables == 1, "表格数量往返", "tables=" + tables);
            Check(rt != null && rt.Rows == 3 && rt.Cols == 4, "表格尺寸往返", rt == null ? "null" : rt.Rows + "x" + rt.Cols);
            Check(rt != null && rt.Get(0, 0) == "区域" && rt.Get(2, 3) == "350", "单元格文本往返",
                rt == null ? "null" : rt.Get(0, 0) + "/" + rt.Get(2, 3));
            Check(back.Paras.Count == 3, "段落数量保持", "paras=" + back.Paras.Count);
            Check(back.Paras[0].Text == "季度经营数据", "表格前段文字保持", back.Paras[0].Text);

            string path = @"E:\NovaOffice\tools\m3-table-test.docx";
            DocxIO.Save(back, path);
            Check(File.Exists(path), "DOCX 文件落盘", new FileInfo(path).Length + " bytes");

            bool hasTbl = false, hasCell = false;
            using (var pkg = Package.Open(path, FileMode.Open, FileAccess.Read))
            {
                var part = pkg.GetPart(new Uri("/word/document.xml", UriKind.Relative));
                using (var s = part.GetStream(FileMode.Open, FileAccess.Read))
                using (var sr = new StreamReader(s, Encoding.UTF8))
                {
                    string xml = sr.ReadToEnd();
                    hasTbl = xml.Contains("<w:tbl") && xml.Contains("</w:tbl>");
                    hasCell = xml.Contains("华南") && xml.Contains("利润");
                }
            }
            Check(hasTbl, "DOCX 包内含 w:tbl", "");
            Check(hasCell, "DOCX 包内含单元格文本", "");

            // 行列增删
            t.InsertRow(1);
            Check(t.Rows == 4 && t.Get(1, 0) == "", "插入行", t.Rows + " rows");
            t.Set(1, 0, "华北");
            t.DeleteRow(1);
            Check(t.Rows == 3 && t.Get(1, 0) == "华南", "删除行", t.Rows + " rows, " + t.Get(1, 0));
            t.InsertCol(2);
            Check(t.Cols == 5 && t.Get(0, 2) == "" && t.Get(0, 3) == "成本", "插入列", t.Cols + " cols");
            t.DeleteCol(2);
            Check(t.Cols == 4 && t.Get(0, 2) == "成本", "删除列", t.Cols + " cols");
            var clone = t.Clone();
            clone.Set(1, 1, "999");
            Check(t.Get(1, 1) == "1280" && clone.Get(1, 1) == "999", "表格深拷贝", "");

            Console.WriteLine("FAILCOUNT=" + fails);
            Environment.ExitCode = fails;
        }
    }
}

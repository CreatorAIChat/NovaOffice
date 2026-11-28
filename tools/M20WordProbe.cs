using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using NovaOffice.Doc;

internal static class M20WordProbe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void Main()
    {
        string dir = "E:\\NovaOffice\\docs\\m20-probe";
        Directory.CreateDirectory(dir);
        var m = DocModel.CreateBlank();
        m.Title = "修订与分节";
        m.Sections[0].HeaderText = "第一节 · 机密";
        m.Sections[0].FooterText = "{page} / {pages}";
        m.Sections[0].PageNumbers = true;

        m.Paras[0].Runs.Clear();
        m.Paras[0].Runs.Add(new DRun { Text = "旧文本", Size = 12, Revision = RevisionKind.Delete });
        m.Paras[0].SectionBreak = true;
        m.Sections.Add(new DocSection { HeaderText = "第二节 · 公开", FooterText = "第二节页脚", PageNumbers = false, Landscape = true });

        var p1 = new DPara { StyleName = "标题 1", SpaceAfter = 14 };
        p1.Runs.Add(new DRun { Text = "新标题", Size = 22, Bold = true, Revision = RevisionKind.Insert });
        m.Paras.Add(p1);
        var p2 = new DPara { StyleName = "正文", SpaceAfter = 8 };
        p2.Runs.Add(new DRun { Text = "正文内容", Size = 11 });
        m.Paras.Add(p2);
        m.Normalize();

        string path = Path.Combine(dir, "m20-word.docx");
        DocxIO.Save(m, path);
        var back = DocxIO.Load(path);
        Check(back.Sections.Count == 2, "WORD_SECTIONS", back.Sections.Count.ToString());
        Check(back.Sections[0].HeaderText == "第一节 · 机密" && back.Sections[1].HeaderText == "第二节 · 公开",
            "WORD_SECTION_HEADERS", back.Sections[0].HeaderText + " / " + back.Sections[1].HeaderText);
        Check(back.Sections[1].Landscape && back.Sections[0].PageNumbers, "WORD_SECTION_PROPS",
            "landscape=" + back.Sections[1].Landscape + " pages=" + back.Sections[0].PageNumbers);
        Check(back.RevisionCount == 2, "WORD_REVISIONS", back.RevisionCount.ToString());
        Check(back.Paras[0].SectionBreak, "WORD_BREAK_FLAG", back.Paras[0].SectionBreak.ToString());
        var st = back.StyleByName("标题 1");
        Check(st != null && st.Bold && Math.Abs(st.Size - 22) < 0.1, "WORD_STYLE", st == null ? "missing" : st.Name + " " + st.Size + " bold=" + st.Bold);
        Check(back.Paras[1].StyleName == "标题 1", "WORD_PSTYLE", back.Paras[1].StyleName);
        Check(back.Paras[0].Runs[0].Revision == RevisionKind.Delete, "WORD_DEL", back.Paras[0].Runs[0].Revision.ToString());
        Check(back.Paras[1].Runs[0].Revision == RevisionKind.Insert, "WORD_INS", back.Paras[1].Runs[0].Revision.ToString());

        back.AcceptAllRevisions();
        Check(back.RevisionCount == 0 && back.Paras[0].Runs[0].Text == "", "WORD_ACCEPT", back.Paras[0].Runs[0].Text + " rev=" + back.RevisionCount);
        var again = DocxIO.Load(path);
        again.RejectAllRevisions();
        Check(again.RevisionCount == 0 && again.Paras[1].Runs[0].Text == "", "WORD_REJECT", again.Paras[1].Runs[0].Text + " rev=" + again.RevisionCount);

        Console.WriteLine("M20 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}

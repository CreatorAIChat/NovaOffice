using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class UiProbe
{
    private static void L(string s)
    {
        System.IO.File.AppendAllText(@"E:\NovaOffice\probe.log", s + "\r\n");
    }

    [DllImport("user32.dll")]
    private static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);

    private static void SaveWindow(Form f, string path)
    {
        L("save window " + path);
        var bmp = new Bitmap(f.Width, f.Height);
        using (var g = Graphics.FromImage(bmp))
        {
            var dc = g.GetHdc();
            PrintWindow(f.Handle, dc, 2);
            g.ReleaseHdc(dc);
        }
        bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        bmp.Dispose();
        L("saved window " + path);
    }

    private static void Save(Control c, string path)
    {
        L("save " + path);
        var bmp = new Bitmap(c.Width, c.Height);
        c.DrawToBitmap(bmp, new Rectangle(0, 0, c.Width, c.Height));
        bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        bmp.Dispose();
        L("saved " + path);
    }

    private static void SetField(object o, string name, object value)
    {
        var f = o.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
        if (f != null) f.SetValue(o, value);
    }

    [STAThread]
    private static void Main()
    {
        try
        {
            L("start");
            Application.EnableVisualStyles();
            Application.ThreadException += (s, e) => L("THREAD: " + e.Exception);
            Run();
            Console.WriteLine("probe done");
            L("done");
        }
        catch (Exception ex)
        {
            L("ERROR: " + ex);
            Console.WriteLine("PROBE ERROR: " + ex);
        }
    }

    private static void Run()
    {

        // 1) 文字文档
        L("doc create");
        var doc = new DocEditor();
        doc.Size = new Size(1220, 800);
        doc.NewBlank();
        var m = doc.Model;
        int a = m.InsertText(0, "NOVA OFFICE 文字引擎", m.StyleAt(0));
        m.ApplyStyle(0, a, r => { r.Bold = true; r.Size = 26; r.Color = Color.FromArgb(18, 20, 24); });
        m.ApplyParagraph(0, a, p => { p.Align = HAlign.Left; p.SpaceAfter = 14f; });
        int b = m.InsertText(a, "\n纯 GDI+ 手写排版的 A4 文档，支持分页、选区、缩放与 DOCX 原生读写。\n", m.StyleAt(a));
        m.ApplyStyle(a, b, r => { r.Size = 11.5f; r.Color = Color.FromArgb(90, 96, 106); });
        int c = m.InsertText(b, "\n一、核心能力\n", m.StyleAt(b));
        m.ApplyStyle(b, c, r => { r.Bold = true; r.Size = 15; });
        string[] lines = new string[]
        {
            "· 段落与字符块模型，支持加粗 / 斜体 / 下划线 / 字色 / 字号。",
            "· 分页排版、页边距、光标闪烁与 IME 组字窗定位。",
            "· 撤销栈采用 DOCX 字节快照，连续输入自动合并。",
            "· 导出标准 WordprocessingML，可直接被 Word / WPS 打开。"
        };
        int pos = c;
        foreach (var line in lines)
        {
            int n = m.InsertText(pos, "\n" + line, m.StyleAt(pos));
            m.ApplyParagraph(pos, n, p => { p.Bullet = true; p.SpaceAfter = 6f; });
            pos = n;
        }
        SetField(doc, "_layoutDirty", true);
        doc.Invalidate();
        Save(doc, @"E:\NovaOffice\probe_doc.png");

        // 2) 表格
        L("sheet create");
        var sheet = new SheetEditor();
        sheet.Size = new Size(1220, 800);
        sheet.NewBlank();
        var sh = sheet.Workbook.Current;
        string[] headers = { "月份", "销售额", "成本", "毛利", "毛利率" };
        for (int i = 0; i < headers.Length; i++)
        {
            sh.SetRaw(0, i, headers[i]);
            var cell = sh.Get(0, i, true);
            cell.Style.Bold = true;
            cell.Style.Bg = Color.FromArgb(236, 240, 245);
            cell.Style.Align = CellAlign.Center;
        }
        object[][] rows = new object[][]
        {
            new object[] { "1 月", 128000, 72000, "=B2-C2", "=D2/B2" },
            new object[] { "2 月", 143500, 79000, "=B3-C3", "=D3/B3" },
            new object[] { "3 月", 156200, 84500, "=B4-C4", "=D4/B4" },
            new object[] { "4 月", 171800, 90200, "=B5-C5", "=D5/B5" },
            new object[] { "合计", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D5)", "=D6/B6" }
        };
        for (int r = 0; r < rows.Length; r++)
            for (int cc = 0; cc < rows[r].Length; cc++)
            {
                sh.SetRaw(r + 1, cc, rows[r][cc] == null ? "" : rows[r][cc].ToString());
                var cell = sh.Get(r + 1, cc, true);
                if (cc >= 1) cell.Style.NumFmt = cc == 4 ? 2 : 1;
                if (r == rows.Length - 1) cell.Style.Bold = true;
            }
        sheet.Invalidate();
        Save(sheet, @"E:\NovaOffice\probe_sheet.png");

        // 3) 幻灯片
        L("slide create");
        var slide = new SlideEditor();
        slide.Size = new Size(1220, 800);
        slide.NewBlank();
        var page = slide.Deck.Current;
        page.Elements.Clear();
        var bar = new ShEle { Kind = ShKind.Rect, X = 88, Y = 96, W = 120, H = 6, Fill = Theme.Accent, Line = Color.Transparent };
        var title = new ShEle { Kind = ShKind.Text, X = 86, Y = 118, W = 1000, H = 90, Text = "NOVA 演示引擎", FontSize = 52, Bold = true, Color = Theme.Ink };
        var sub = new ShEle { Kind = ShKind.Text, X = 90, Y = 214, W = 900, H = 40, Text = "16:9 画布 · 对象拖拽缩放 · 全屏放映 · PPTX 打包", FontSize = 18, Color = Color.FromArgb(120, 126, 136) };
        var card1 = new ShEle { Kind = ShKind.Rect, X = 88, Y = 320, W = 320, H = 180, Fill = Theme.Alpha(Theme.Accent, 80), Line = Theme.AccentDark };
        var card2 = new ShEle { Kind = ShKind.Rect, X = 440, Y = 320, W = 320, H = 180, Fill = Theme.Alpha(Theme.Blue, 80), Line = Theme.Blue };
        var card3 = new ShEle { Kind = ShKind.Rect, X = 792, Y = 320, W = 320, H = 180, Fill = Theme.Alpha(Theme.Amber, 90), Line = Color.Transparent };
        page.Elements.Add(bar); page.Elements.Add(title); page.Elements.Add(sub);
        page.Elements.Add(card1); page.Elements.Add(card2); page.Elements.Add(card3);
        SetField(slide, "_sel", 3);
        slide.Invalidate();
        Save(slide, @"E:\NovaOffice\probe_slide.png");

        // 4) 主窗体集成（三种编辑器各抓一张）
        L("form create");
        var form = new MainForm();
        form.Size = new Size(1380, 880);
        form.Show();
        Application.DoEvents();

        var nd = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var edsField = typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic);

        nd.Invoke(form, new object[] { EditorKind.Doc });
        Application.DoEvents();
        var eds = (System.Collections.Generic.List<IEditor>)edsField.GetValue(form);
        var activeDoc = (DocEditor)eds[eds.Count - 1];
        var dm = activeDoc.Model;
        int ta = dm.InsertText(0, "NOVA OFFICE  ·  桌面办公套件\n", dm.StyleAt(0));
        dm.ApplyStyle(0, ta, r => { r.Bold = true; r.Size = 22; });
        dm.InsertText(ta, "\n这是一份由自绘富文本引擎排版的示例文档。Ribbon、标签栏、状态栏与纸面全部由 GDI+ 绘制。", dm.StyleAt(ta));
        SetField(activeDoc, "_layoutDirty", true);
        form.Refresh();
        Application.DoEvents();
        SaveWindow(form, @"E:\NovaOffice\probe_main_doc.png");

        nd.Invoke(form, new object[] { EditorKind.Sheet });
        Application.DoEvents();
        var eds2 = (System.Collections.Generic.List<IEditor>)edsField.GetValue(form);
        var sh2 = ((SheetEditor)eds2[eds2.Count - 1]).Workbook.Current;
        sh2.SetRaw(0, 0, "姓名"); sh2.SetRaw(0, 1, "部门"); sh2.SetRaw(0, 2, "绩效");
        sh2.SetRaw(1, 0, "林一"); sh2.SetRaw(1, 1, "设计"); sh2.SetRaw(1, 2, "96");
        sh2.SetRaw(2, 0, "陈二"); sh2.SetRaw(2, 1, "研发"); sh2.SetRaw(2, 2, "88");
        sh2.SetRaw(3, 0, "平均"); sh2.SetRaw(3, 2, "=AVERAGE(C2:C3)");
        form.Refresh();
        Application.DoEvents();
        SaveWindow(form, @"E:\NovaOffice\probe_main_sheet.png");

        nd.Invoke(form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        form.Refresh();
        Application.DoEvents();
        SaveWindow(form, @"E:\NovaOffice\probe_main_slide.png");

        form.Hide();
        form.Close();
        L("form closed");

        Console.WriteLine("probe done");
    }
}

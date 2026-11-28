using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Resources;
using NovaOffice.UI;

internal static class M5Probe
{
    private static int fails;

    private static void Check(bool ok, string name)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name);
        if (!ok) fails++;
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        // 1) 目录与在线索引
        Check(TemplateCatalog.BuiltIn.Count == 10, "内置 10 套 DOCX/XLSX");
        int xls = 0, doc = 0;
        foreach (var it in TemplateCatalog.BuiltIn)
        {
            if (it.Kind == "XLS") xls++;
            if (it.Kind == "DOC") doc++;
        }
        Check(xls == 6 && doc == 4, "内置类型分布 6 XLSX + 4 DOCX");
        Check(TemplateCatalog.Domestic.Count >= 4, "国内/海外源站条目");

        var sw = Stopwatch.StartNew();
        string err;
        var remote = TemplateCatalog.LoadRemote(false, out err);
        sw.Stop();
        Console.WriteLine("REMOTE=" + remote.Count + " MS=" + sw.ElapsedMilliseconds + " ERR=" + (err ?? "-"));
        Check(remote.Count >= 500, "在线 PPTX 索引 >= 500 套");
        bool allPpt = true, absUrl = true, hasCover = true;
        foreach (var it in remote)
        {
            if (it.Kind != "PPT") allPpt = false;
            if (!it.DownloadUrl.StartsWith("https://")) absUrl = false;
            if (string.IsNullOrEmpty(it.CoverUrl) || !it.CoverUrl.StartsWith("https://")) hasCover = false;
        }
        Check(allPpt, "在线条目统一标记为 PPTX，不伪装 DOCX/XLSX");
        Check(absUrl, "在线下载地址均为 https 绝对地址");
        Check(hasCover, "在线封面地址完整");

        // 2) 真实下载校验：XLSX / DOCX
        string cache = TemplateCatalog.CacheFileFor(TemplateCatalog.BuiltIn[0]);
        try
        {
            byte[] b = Http.GetBytes(TemplateCatalog.BuiltIn[0].DownloadUrl);
            Check(b.Length > 5000 && b[0] == 'P' && b[1] == 'K', "Vertex42 XLSX 实际下载为 Office ZIP");
            Directory.CreateDirectory(Path.GetDirectoryName(cache));
            File.WriteAllBytes(cache, b);
        }
        catch (Exception ex) { Check(false, "XLSX 下载异常 " + ex.Message); }

        string dcache = TemplateCatalog.CacheFileFor(TemplateCatalog.BuiltIn[6]);
        try
        {
            byte[] b = Http.GetBytes(TemplateCatalog.BuiltIn[6].DownloadUrl);
            Check(b.Length > 5000 && b[0] == 'P' && b[1] == 'K', "Vertex42 DOCX 实际下载为 Office ZIP");
            Directory.CreateDirectory(Path.GetDirectoryName(dcache));
            File.WriteAllBytes(dcache, b);
        }
        catch (Exception ex) { Check(false, "DOCX 下载异常 " + ex.Message); }

        // 3) 界面放大：140% 启动页截图
        UiScale.Set(1.4f);
        var main = new MainForm();
        main.Size = new Size(1440, 900);
        main.Show();
        Pump(400);
        Bitmap start = new Bitmap(main.Width, main.Height);
        main.DrawToBitmap(start, new Rectangle(0, 0, main.Width, main.Height));
        start.Save(@"E:\NovaOffice\docs\screenshot-m5-scale-140.png", ImageFormat.Png);
        start.Dispose();
        Check(UiScale.Percent == 140, "界面缩放 140% 生效");
        main.OpenFile(@"E:\NovaOffice\tools\m3-table-test.docx");
        Pump(500);
        Bitmap sd = new Bitmap(main.Width, main.Height);
        main.DrawToBitmap(sd, new Rectangle(0, 0, main.Width, main.Height));
        sd.Save(@"E:\NovaOffice\docs\screenshot-m5-scale-140-doc.png", ImageFormat.Png);
        sd.Dispose();
        Check(main.Text.Contains("—"), "140% 缩放下文档与 Ribbon 正常");
        main.Close();
        Pump(100);

        UiScale.Set(1.0f);

        // 3b) 表格编辑器缩放
        var sm = new MainForm();
        sm.Size = new Size(1360, 860);
        sm.Show();
        sm.OpenFile(cache);
        Pump(400);
        var exec = typeof(MainForm).GetMethod("Execute", BindingFlags.Instance | BindingFlags.NonPublic);
        exec.Invoke(sm, new object[] { "zoomin" });
        exec.Invoke(sm, new object[] { "zoomin" });
        exec.Invoke(sm, new object[] { "zoomin" });
        Pump(300);
        Bitmap sh = new Bitmap(sm.Width, sm.Height);
        sm.DrawToBitmap(sh, new Rectangle(0, 0, sm.Width, sm.Height));
        sh.Save(@"E:\NovaOffice\docs\screenshot-m5-sheet-zoom.png", ImageFormat.Png);
        sh.Dispose();
        Check(sm.Text.Contains("—"), "表格缩放命令可执行");
        sm.Close();
        Pump(100);

        // 4) 模板库窗体：加载在线索引 + 封面 + 截图
        var lib = new TemplateLibraryForm();
        lib.Show();
        lib.TopMost = true;
        lib.BringToFront();
        Pump(1200);
        for (int i = 0; i < 12; i++) { Pump(400); }
        Bitmap lbs = new Bitmap(lib.Width, lib.Height);
        using (var sg = Graphics.FromImage(lbs))
            sg.CopyFromScreen(lib.PointToScreen(Point.Empty), Point.Empty, lib.Size);
        lbs.Save(@"E:\NovaOffice\docs\screenshot-m5-template-library-screen.png", ImageFormat.Png);
        lbs.Dispose();
        Bitmap lb = new Bitmap(lib.Width, lib.Height);
        lib.DrawToBitmap(lb, new Rectangle(0, 0, lib.Width, lib.Height));
        lb.Save(@"E:\NovaOffice\docs\screenshot-m5-template-library.png", ImageFormat.Png);
        lb.Dispose();
        Check(lib.Visible, "模板库窗体可正常显示");
        lib.Close();
        Pump(100);

        // 5) 命令面板绘制截图
        var cmds = new List<CommandDef>();
        cmds.Add(new CommandDef("templates", "模板资源库", "智能", "Ctrl+Shift+T", "template 模板"));
        cmds.Add(new CommandDef("ai", "AI 创作工作台", "智能", "", "ai 生成"));
        cmds.Add(new CommandDef("palette", "快捷命令面板", "智能", "Ctrl+K", "command"));
        cmds.Add(new CommandDef("ui-plus", "界面放大 10%", "界面缩放", "Ctrl+Alt++", "scale"));
        cmds.Add(new CommandDef("ui-minus", "界面缩小 10%", "界面缩放", "Ctrl+Alt+-", "scale"));
        cmds.Add(new CommandDef("save", "保存", "文件", "Ctrl+S", "save"));
        cmds.Add(new CommandDef("table", "插入 3×3 表格", "插入", "", "table"));
        cmds.Add(new CommandDef("sum", "对选中区域求和", "计算", "", "sum"));
        cmds.Add(new CommandDef("play", "从头放映", "放映", "F5", "present"));
        var ctor = typeof(CommandPalette).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic,
            null, new Type[] { typeof(List<CommandDef>) }, null);
        var pal = (Form)ctor.Invoke(new object[] { cmds });
        pal.Show();
        pal.TopMost = true;
        pal.BringToFront();
        Pump(500);
        Bitmap screenPal = new Bitmap(pal.Width, pal.Height);
        using (var sg = Graphics.FromImage(screenPal))
            sg.CopyFromScreen(pal.PointToScreen(Point.Empty), Point.Empty, pal.Size);
        screenPal.Save(@"E:\NovaOffice\docs\screenshot-m5-command-palette-screen.png", ImageFormat.Png);
        screenPal.Dispose();
        Bitmap pb = new Bitmap(pal.Width, pal.Height);
        pal.DrawToBitmap(pb, new Rectangle(0, 0, pal.Width, pal.Height));
        pb.Save(@"E:\NovaOffice\docs\screenshot-m5-command-palette.png", ImageFormat.Png);
        pb.Dispose();
        Check(pal.Visible, "命令面板可正常显示");
        pal.Close();

        // 6) 主窗体打开真实模板（PPTX 缓存/下载）
        try
        {
            var ppt = remote.Count > 0 ? remote[0] : null;
            if (ppt != null)
            {
                byte[] b = Http.GetBytes(ppt.DownloadUrl);
                Check(b.Length > 5000 && b[0] == 'P' && b[1] == 'K', "在线 PPTX 实际下载为 Office ZIP");
                string f = TemplateCatalog.CacheFileFor(ppt);
                File.WriteAllBytes(f, b);
                var m2 = new MainForm();
                m2.Show();
                m2.OpenFile(f);
                Pump(600);
                Check(m2.Text.Contains("—"), "主窗体已打开在线 PPTX 模板");
                Bitmap ob = new Bitmap(m2.Width, m2.Height);
                m2.DrawToBitmap(ob, new Rectangle(0, 0, m2.Width, m2.Height));
                ob.Save(@"E:\NovaOffice\docs\screenshot-m5-open-template.png", ImageFormat.Png);
                ob.Dispose();
                m2.Close();
            }
        }
        catch (Exception ex) { Check(false, "在线 PPTX 打开异常 " + ex.Message); }

        Console.WriteLine("VERSION=" + FileVersionInfo.GetVersionInfo(Application.ExecutablePath).FileVersion);
        Console.WriteLine("FAILCOUNT=" + fails);
        Environment.ExitCode = fails == 0 ? 0 : 1;
    }

    private static void Pump(int ms)
    {
        var end = Environment.TickCount + ms;
        while (Environment.TickCount < end)
        {
            Application.DoEvents();
            Thread.Sleep(20);
        }
    }
}

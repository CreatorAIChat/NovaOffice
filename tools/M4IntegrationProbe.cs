using System;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Ai;
using NovaOffice.Core;
using NovaOffice.Doc;

internal static class M4IntegrationProbe
{
    private static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : " :: " + detail));
        if (!ok) Environment.ExitCode = 1;
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        var form = new MainForm();
        form.Size = new Size(1380, 880);
        form.Show();

        var dm = new DocModel { Title = "AI 集成测试" };
        var title = new DPara { Align = HAlign.Center, SpaceAfter = 12f };
        title.Runs.Add(new DRun { Text = "NOVA AI 集成测试文档", Size = 20f, Bold = true, Color = Theme.Ink, Font = Theme.UiFamily });
        dm.Paras.Add(title);
        var body = new DPara { Align = HAlign.Left };
        body.Runs.Add(new DRun { Text = "这段内容来自 AiGenerated 字节，打开后应成为未保存的新文档。", Size = 11f, Color = Theme.Text, Font = Theme.UiFamily });
        dm.Paras.Add(body);
        byte[] bytes = DocxIO.ToBytes(dm);

        var generated = new AiGenerated
        {
            Kind = AiOutputKind.Doc,
            Title = "AI 集成测试",
            Summary = "文字文档 · 2 段",
            Bytes = bytes
        };

        var open = typeof(MainForm).GetMethod("OpenGenerated", BindingFlags.Instance | BindingFlags.NonPublic);
        open.Invoke(form, new object[] { generated });
        Application.DoEvents();
        Thread.Sleep(250);
        Application.DoEvents();

        var editorsField = typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic);
        var pathsField = typeof(MainForm).GetField("_paths", BindingFlags.Instance | BindingFlags.NonPublic);
        var titlesField = typeof(MainForm).GetField("_titles", BindingFlags.Instance | BindingFlags.NonPublic);
        var editors = (List<IEditor>)editorsField.GetValue(form);
        var paths = (List<string>)pathsField.GetValue(form);
        var titles = (List<string>)titlesField.GetValue(form);

        Check("生成结果已打开", editors.Count == 1, editors.Count.ToString());
        Check("路径置空（未保存）", paths.Count == 1 && paths[0] == null, paths.Count == 0 ? "empty" : paths[0]);
        Check("标题写入标签", titles.Count == 1 && titles[0] == "AI 集成测试", titles.Count == 0 ? "empty" : titles[0]);
        Check("脏标记生效", editors.Count == 1 && editors[0].IsDirty, editors.Count == 0 ? "empty" : editors[0].IsDirty.ToString());

        var bmp = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(bmp, new Rectangle(0, 0, form.Width, form.Height));
        bmp.Save(@"E:\NovaOffice\docs\screenshot-ai-generated.png", System.Drawing.Imaging.ImageFormat.Png);
        bmp.Dispose();
        form.Hide();
        Console.WriteLine("M4 integration PASS");
        Environment.Exit(Environment.ExitCode);
    }
}

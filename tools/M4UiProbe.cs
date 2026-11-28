using System;
using System.Drawing;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Ai;
using NovaOffice.Core;

internal static class M4UiProbe
{
    private static void Save(Control c, string path)
    {
        var bmp = new Bitmap(c.Width, c.Height);
        c.DrawToBitmap(bmp, new Rectangle(0, 0, c.Width, c.Height));
        bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        bmp.Dispose();
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();

        var form = new MainForm();
        form.Size = new Size(1380, 880);
        form.Show();
        Application.DoEvents();
        Thread.Sleep(300);
        Save(form, @"E:\NovaOffice\docs\screenshot-ai-start.png");

        var nd = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        nd.Invoke(form, new object[] { EditorKind.Doc });
        Application.DoEvents();
        Thread.Sleep(250);
        Application.DoEvents();
        Save(form, @"E:\NovaOffice\docs\screenshot-ai-ribbon.png");

        var studio = new AiStudioForm();
        studio.Show();
        Application.DoEvents();
        foreach (Control c in studio.Controls)
        {
            if (c is TextBox && ((TextBox)c).Multiline)
            {
                ((TextBox)c).Text = "为佛山一家智能硬件公司制作一份 2026 年 Q4 产品复盘：\n包含市场表现、渠道反馈、主要问题与下季度计划，\n语气商务简洁，适合管理层阅读。";
                break;
            }
        }
        Application.DoEvents();
        Thread.Sleep(300);
        Application.DoEvents();
        Save(studio, @"E:\NovaOffice\docs\screenshot-ai-studio.png");
        studio.Close();
        form.Close();
        Console.WriteLine("M4 UI captured");
    }
}

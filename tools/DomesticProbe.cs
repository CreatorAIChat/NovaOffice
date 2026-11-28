using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using NovaOffice.Resources;

internal static class DomesticProbe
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

        var lib = new TemplateLibraryForm();
        lib.Size = new Size(1238, 788);
        lib.StartPosition = FormStartPosition.Manual;
        lib.Location = new Point(10, 10);
        lib.Show();
        Pump(250);

        var select = typeof(TemplateLibraryForm).GetMethod("SelectTab", BindingFlags.Instance | BindingFlags.NonPublic);
        select.Invoke(lib, new object[] { "DOM" });
        Pump(500);

        var searchField = typeof(TemplateLibraryForm).GetField("_search", BindingFlags.Instance | BindingFlags.NonPublic);
        var listField = typeof(TemplateLibraryForm).GetField("_listCard", BindingFlags.Instance | BindingFlags.NonPublic);
        var domField = typeof(TemplateLibraryForm).GetField("_domRects", BindingFlags.Instance | BindingFlags.NonPublic);
        var search = (Control)searchField.GetValue(lib);
        var list = (Rectangle)listField.GetValue(lib);
        var dom = (Rectangle[])domField.GetValue(lib);

        Check(!search.Visible, "国内站点页隐藏模板搜索框");
        Check(dom[0].Top > list.Top + 66, "来源卡片与标题/说明分离");
        Check(dom[0].Top > search.Bottom + 8, "来源卡片不压住搜索框位置");

        Bitmap shot = new Bitmap(lib.Width, lib.Height);
        lib.DrawToBitmap(shot, new Rectangle(0, 0, lib.Width, lib.Height));
        shot.Save(@"E:\NovaOffice\docs\screenshot-template-domestic.png", ImageFormat.Png);
        shot.Dispose();

        lib.Close();
        Pump(100);
        Console.WriteLine("FAILCOUNT=" + fails);
        Environment.ExitCode = fails == 0 ? 0 : 1;
    }

    private static void Pump(int ms)
    {
        var end = Environment.TickCount + ms;
        while (Environment.TickCount < end)
        {
            Application.DoEvents();
            Thread.Sleep(15);
        }
    }
}

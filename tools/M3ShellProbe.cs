using System;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

internal static class M3ShellProbe
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        var form = new NovaOffice.MainForm();
        form.Size = new Size(1360, 860);
        form.Show();
        form.OpenFile(@"E:\NovaOffice\tools\m3-table-test.docx");
        var build = form.GetType().GetMethod("BuildRibbon", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
        build.Invoke(form, new object[] { 1 });
        Application.DoEvents();
        Thread.Sleep(400);
        Application.DoEvents();
        var bmp = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(bmp, new Rectangle(0, 0, form.Width, form.Height));
        bmp.Save(@"E:\NovaOffice\docs\screenshot-doc-m3-shell.png", System.Drawing.Imaging.ImageFormat.Png);
        bmp.Dispose();
        form.Close();
        Console.WriteLine("M3 shell captured");
    }
}

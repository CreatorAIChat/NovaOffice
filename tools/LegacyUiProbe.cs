using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NovaOffice;

internal static class LegacyUiProbe
{
    [DllImport("user32.dll")]
    private static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);

    private static void Shot(Form f, string path)
    {
        var bmp = new Bitmap(f.Width, f.Height);
        using (var g = Graphics.FromImage(bmp))
        {
            var dc = g.GetHdc();
            PrintWindow(f.Handle, dc, 2);
            g.ReleaseHdc(dc);
        }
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

        form.OpenFile(@"E:\NovaOffice\_legacy\SampleDoc.doc");
        Application.DoEvents();
        Shot(form, @"E:\NovaOffice\_legacy\ui_legacy_doc.png");

        form.OpenFile(@"E:\NovaOffice\_legacy\3dFormulas.xls");
        Application.DoEvents();
        Shot(form, @"E:\NovaOffice\_legacy\ui_legacy_sheet.png");

        form.OpenFile(@"E:\NovaOffice\_legacy\SampleShow.ppt");
        Application.DoEvents();
        Shot(form, @"E:\NovaOffice\_legacy\ui_legacy_slide.png");

        form.Close();
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Doc;

internal static class M9Shot
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        var form = new Form { ClientSize = new Size(920, 1250), ShowInTaskbar = false };
        form.StartPosition = FormStartPosition.Manual;
        form.Location = new Point(-4000, 0);
        var doc = new DocEditor { Dock = DockStyle.Fill };
        doc.SetHeaderFooter("NOVA OFFICE · 机密文件 · {page}/{pages}", "内部资料 · 请勿外传");
        doc.SetPageNumbers(true);
        doc.ZoomOut();
        doc.ZoomOut();
        form.Controls.Add(doc);
        form.Show();
        Application.DoEvents();
        doc.Refresh();
        Application.DoEvents();

        using (var bmp = new Bitmap(form.ClientSize.Width, form.ClientSize.Height))
        {
            doc.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
            bmp.Save("E:\\NovaOffice\\docs\\m9-doc-chrome.png", System.Drawing.Imaging.ImageFormat.Png);
        }
        form.Dispose();
        Console.WriteLine("OK m9-doc-chrome.png");
    }
}

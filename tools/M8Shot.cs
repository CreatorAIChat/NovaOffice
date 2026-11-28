using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;

internal static class M8Shot
{
    [STAThread]
    private static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        string kind = args.Length > 0 ? args[0] : "doc";
        int tab = args.Length > 1 ? int.Parse(args[1]) : 1;
        string path = args.Length > 2 ? args[2] : "E:\\NovaOffice\\docs\\m8-shot.png";

        var form = new NovaOffice.MainForm();
        form.ClientSize = new Size(1362, 818);
        form.StartPosition = FormStartPosition.Manual;
        form.Location = new Point(-4000, 0);
        form.ShowInTaskbar = false;
        form.Show();
        Application.DoEvents();

        var newDoc = typeof(NovaOffice.MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var build = typeof(NovaOffice.MainForm).GetMethod("BuildRibbon", BindingFlags.Instance | BindingFlags.NonPublic);
        var kindType = typeof(NovaOffice.Core.EditorKind);
        object k = Enum.Parse(kindType, kind.Equals("sheet", StringComparison.OrdinalIgnoreCase) ? "Sheet"
            : (kind.Equals("slide", StringComparison.OrdinalIgnoreCase) ? "Slide" : "Doc"));
        newDoc.Invoke(form, new object[] { k });
        build.Invoke(form, new object[] { tab });
        form.PerformLayout();
        form.Refresh();
        Application.DoEvents();

        using (var bmp = new Bitmap(form.ClientSize.Width, form.ClientSize.Height))
        {
            form.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
        form.Dispose();
        Console.WriteLine("OK " + path);
    }
}

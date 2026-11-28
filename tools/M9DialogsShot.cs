using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;
using NovaOffice.UI;

internal static class M9DialogsShot
{
    private static void Shoot(Form f, string path)
    {
        f.StartPosition = FormStartPosition.Manual;
        f.Location = new Point(-4200, 0);
        f.ShowInTaskbar = false;
        f.Show();
        Application.DoEvents();
        using (var bmp = new Bitmap(f.Width, f.Height))
        {
            f.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
        f.Dispose();
        Console.WriteLine("OK " + path);
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        var ctor = typeof(ConditionalForm).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic,
            null, new Type[] { typeof(SheetConditional), typeof(string) }, null);
        var cf = (Form)ctor.Invoke(new object[] { null, "A1:D12" });
        Shoot(cf, "E:\\NovaOffice\\docs\\m9-conditional-dialog.png");

        var doc = new DocEditor();
        doc.AddComment("请核对本段数据来源，并在发布前更新图表。");
        var cm = new CommentsForm(doc);
        Shoot(cm, "E:\\NovaOffice\\docs\\m9-comments-dialog.png");
        doc.Dispose();

        var slide = new SlideEditor();
        slide.SetNotes("开场先讲背景，再展示本季度增长数据。强调华东区的环比提升。");
        var nm = new NotesForm(slide);
        Shoot(nm, "E:\\NovaOffice\\docs\\m9-notes-dialog.png");
        slide.Dispose();
    }
}

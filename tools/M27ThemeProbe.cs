using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.UI;

public static class M27ThemeProbe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
        if (!ok) _fail++;
    }

    private static Panel BodyOf(Form f)
    {
        foreach (Control c in f.Controls) if (c is Panel) return (Panel)c;
        return null;
    }

    private static Button CloseOf(Form f)
    {
        foreach (Control c in f.Controls) if (c is Button && ((Button)c).Text == "×") return (Button)c;
        return null;
    }

    private static void Snap(Form f, string path)
    {
        using (var bmp = new Bitmap(f.Width, f.Height))
        {
            f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
    }

    public static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        string dir = args.Length > 0 ? args[0] : "docs\\m27-probe";

        var sizeCtor = typeof(PptImageSizeForm).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[] { typeof(float), typeof(float) }, null);
        var cropCtor = typeof(PptImageCropForm).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[] { typeof(float), typeof(float), typeof(float), typeof(float) }, null);
        Check(sizeCtor != null, "size dialog constructor", null);
        Check(cropCtor != null, "crop dialog constructor", null);
        if (sizeCtor == null || cropCtor == null) return 1;

        using (var src = Image.FromFile(System.IO.Path.Combine(dir, "m27-image.png")))
        {
            var size = (Form)sizeCtor.Invoke(new object[] { 480f, 320f });
            size.Show(); Application.DoEvents();
            var sb = BodyOf(size);
            var sclose = CloseOf(size);
            Check(size.FormBorderStyle == FormBorderStyle.None && sb != null && sclose != null, "size dialog themed chrome", null);
            Check(sb != null && sb.Width == 420 && sb.Height == 246, "size dialog body size", sb == null ? "null" : sb.Width + "x" + sb.Height);
            Snap(size, System.IO.Path.Combine(dir, "m27-size-dialog.png"));
            size.Close();

            var crop = (Form)cropCtor.Invoke(new object[] { 0.1f, 0.05f, 0.2f, 0.1f });
            crop.Show(); Application.DoEvents();
            var cb = BodyOf(crop);
            Check(crop.FormBorderStyle == FormBorderStyle.None && cb != null && CloseOf(crop) != null, "crop dialog themed chrome", null);
            Check(cb != null && cb.Width == 420 && cb.Height == 214, "crop dialog body size", cb == null ? "null" : cb.Width + "x" + cb.Height);
            Snap(crop, System.IO.Path.Combine(dir, "m27-crop-dialog.png"));
            crop.Close();

            var fx = (Form)typeof(PptImageEffectsForm).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null,
                new Type[] { typeof(Image), typeof(NovaOffice.Slide.ImageEffectSettings) }, null)
                .Invoke(new object[] { src, new NovaOffice.Slide.ImageEffectSettings { Brightness = 25, Contrast = 15, BorderWidth = 5, BorderColor = Color.Red, Shadow = true } });
            fx.Show(); Application.DoEvents();
            Check(fx.FormBorderStyle == FormBorderStyle.None && BodyOf(fx) != null && CloseOf(fx) != null, "effects dialog themed chrome", null);
            fx.Close();
        }

        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILURES " + _fail));
        return _fail == 0 ? 0 : 2;
    }
}

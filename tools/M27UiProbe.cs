using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.Slide;
using NovaOffice.UI;

public static class M27UiProbe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
        if (!ok) _fail++;
    }

    public static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        string dir = args.Length > 0 ? args[0] : "docs\\m27-probe";
        var ctor = typeof(PptImageEffectsForm).GetConstructor(
            BindingFlags.Instance | BindingFlags.NonPublic, null,
            new Type[] { typeof(Image), typeof(ImageEffectSettings) }, null);
        Check(ctor != null, "effects dialog constructor", null);
        if (ctor == null) return 1;

        using (var src = Image.FromFile(System.IO.Path.Combine(dir, "m27-image.png")))
        {
            var f = (Form)ctor.Invoke(new object[] { src, new ImageEffectSettings { Brightness = 25, BorderWidth = 4, BorderColor = Color.Red, Shadow = true } });
            f.Show();
            Application.DoEvents();

            NovaTrackBar bright = null, contrast = null, alpha = null;
            NumericUpDown border = null;
            CheckBox gray = null, shadow = null;
            Button colorBtn = null, reset = null, ok = null;
            Panel body = null;
            foreach (Control c in f.Controls) if (c is Panel) { body = (Panel)c; break; }
            Check(body != null, "effects dialog body", null);
            if (body == null) { f.Close(); return 2; }
            int bars = 0;
            foreach (Control c in body.Controls)
            {
                if (c is NovaTrackBar)
                {
                    bars++;
                    if (bright == null) bright = (NovaTrackBar)c;
                    else if (contrast == null) contrast = (NovaTrackBar)c;
                    else alpha = (NovaTrackBar)c;
                }
                if (c is NumericUpDown) border = (NumericUpDown)c;
                if (c is CheckBox) { if (gray == null) gray = (CheckBox)c; else shadow = (CheckBox)c; }
                if (c is Button)
                {
                    var b = (Button)c;
                    if (b.Text == "边框颜色") colorBtn = b;
                    else if (b.Text == "重置效果") reset = b;
                    else if (b.Text == "确定") ok = b;
                }
            }
            Check(bars == 3 && bright != null && contrast != null && alpha != null, "effects sliders", bars.ToString());
            Check(border != null && gray != null && shadow != null && colorBtn != null && reset != null && ok != null,
                "effects controls", null);
            if (border == null || gray == null || shadow == null || colorBtn == null || reset == null || ok == null)
            { f.Close(); return 2; }
            Check(gray.Text == "灰度图片" && shadow.Text == "外阴影", "effects checkboxes", null);

            bright.Value = 25; contrast.Value = 15; alpha.Value = 0; gray.Checked = false; shadow.Checked = true; border.Value = 5m;
            Application.DoEvents();
            Check(border.Value == 5m, "border width input", border.Value.ToString());

            using (var bmp = new Bitmap(f.Width, f.Height))
            {
                f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
                bmp.Save(System.IO.Path.Combine(dir, "m27-effects-dialog.png"), System.Drawing.Imaging.ImageFormat.Png);
            }

            reset.PerformClick();
            Application.DoEvents();
            Check(bright.Value == 0 && contrast.Value == 0 && alpha.Value == 0 && !gray.Checked && !shadow.Checked && border.Value == 0m,
                "effects reset", null);

            bright.Value = 30; gray.Checked = true; border.Value = 3m;
            Application.DoEvents();
            ok.PerformClick();
            var result = (ImageEffectSettings)typeof(PptImageEffectsForm).GetProperty("Result").GetValue(f, null);
            Check(result != null && result.Brightness == 30 && result.Grayscale && result.BorderWidth == 3,
                "effects dialog result", result == null ? "null" : result.Brightness + "/" + result.BorderWidth);

            f.Close();
        }
        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILURES " + _fail));
        return _fail == 0 ? 0 : 2;
    }
}

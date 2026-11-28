using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.UI;

public static class M26DialogProbe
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
        string dir = args.Length > 0 ? args[0] : "docs\\m26-probe";
        var ctor = typeof(PptImageSizeForm).GetConstructor(
            BindingFlags.Instance | BindingFlags.NonPublic, null,
            new Type[] { typeof(float), typeof(float) }, null);
        Check(ctor != null, "image size dialog constructor", null);
        if (ctor == null) return 1;

        var f = (Form)ctor.Invoke(new object[] { 480f, 320f });
        f.Show();
        Application.DoEvents();

        NumericUpDown w = null, h = null;
        CheckBox lockBox = null;
        Button fit = null, reset = null;
        foreach (Control c in f.Controls)
        {
            if (c is NumericUpDown) { if (w == null) w = (NumericUpDown)c; else h = (NumericUpDown)c; }
            if (c is CheckBox) lockBox = (CheckBox)c;
            if (c is Button && ((Button)c).Text == "适应页面") fit = (Button)c;
            if (c is Button && ((Button)c).Text == "还原比例") reset = (Button)c;
        }
        Check(w != null && h != null && lockBox != null && fit != null && reset != null,
            "image size controls present", null);

        Check(lockBox.Checked, "aspect lock default on", null);
        w.Value = 640m;
        Application.DoEvents();
        Check(Math.Abs((float)h.Value - 426.7f) < 0.11f, "locked width updates height", h.Value.ToString("0.0"));

        h.Value = 300m;
        Application.DoEvents();
        Check(Math.Abs((float)w.Value - 450f) < 0.11f, "locked height updates width", w.Value.ToString("0.0"));

        lockBox.Checked = false;
        w.Value = 500m;
        h.Value = 200m;
        Application.DoEvents();
        Check((float)w.Value == 500f && (float)h.Value == 200f, "unlocked independent size", w.Value + "x" + h.Value);

        fit.PerformClick();
        Application.DoEvents();
        Check(Math.Abs((float)w.Value - 1152f) < 0.11f, "fit to slide width", w.Value.ToString("0.0"));
        Check(Math.Abs((float)h.Value - 460.8f) < 0.11f, "fit keeps ratio", h.Value.ToString("0.0"));

        reset.PerformClick();
        Application.DoEvents();
        Check(Math.Abs((float)h.Value - 720f) < 0.11f, "restore ratio clamps height", h.Value.ToString("0.0"));
        Check(Math.Abs((float)w.Value - 1080f) < 0.11f, "restore ratio keeps aspect", w.Value.ToString("0.0"));

        using (var bmp = new Bitmap(f.Width, f.Height))
        {
            f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
            bmp.Save(System.IO.Path.Combine(dir, "m26-image-size-dialog.png"), System.Drawing.Imaging.ImageFormat.Png);
        }
        f.Close();
        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILURES " + _fail));
        return _fail == 0 ? 0 : 1;
    }
}

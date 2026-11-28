using System;
using System.Collections;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.UI;

internal static class M32UiScaleProbe
{
    private static MainForm _form;
    private static IList _editors;
    private static int _fail;
    private static string _tag;

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void CheckStart()
    {
        object start = typeof(MainForm).GetField("_start", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);
        var control = (Control)start;
        var rects = (Rectangle[])start.GetType().GetField("_cardRects", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(start);
        bool ok = true;
        foreach (var r in rects)
            if (r.Width <= 0 || r.Height <= 0 || r.Right > control.Width || r.Bottom > control.Height) ok = false;
        Check(ok, "m32-start-" + _tag + " cards inside", control.Width + "x" + control.Height);
    }

    private static void CheckRibbon(string name)
    {        object ribbon = typeof(MainForm).GetField("_ribbon", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);
        var control = (Control)ribbon;
        var hits = (IList)ribbon.GetType().GetField("_itemHits", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(ribbon);
        var fontMethod = ribbon.GetType().GetMethod("LabelFont", BindingFlags.Instance | BindingFlags.NonPublic);
        var font = (Font)fontMethod.Invoke(ribbon, null);
        bool ok = hits != null && hits.Count > 0;
        string detail = (hits == null ? 0 : hits.Count) + " items / width " + control.Width;
        if (hits != null)
        {
            foreach (var hit in hits)
            {
                var rect = (Rectangle)hit.GetType().GetField("Rect").GetValue(hit);
                var item = hit.GetType().GetField("Item").GetValue(hit);
                string label = (string)item.GetType().GetField("Label").GetValue(item);
                if (rect.Right > control.Width || TextRenderer.MeasureText(label, font).Width > rect.Width + 1)
                {
                    ok = false;
                    detail += " [" + label + " " + rect.Right + "/" + control.Width + "]";
                }
            }
        }
        Check(ok, name + " ribbon labels fit", detail);
    }

    private static void RunTabs(string prefix, MethodInfo build, string dir, string tag)
    {
        object ribbon = typeof(MainForm).GetField("_ribbon", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);
        var tabs = (System.Collections.Generic.List<string>)ribbon.GetType().GetField("_tabs", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(ribbon);
        int n = tabs == null ? 0 : tabs.Count;
        for (int i = 0; i < n; i++)
        {
            build.Invoke(_form, new object[] { i });
            Application.DoEvents();
            CheckRibbon(prefix + "-tab" + i + "-" + tag);
            if (i == 1) Shot(Path.Combine(dir, prefix + "-" + tag + ".png"));
        }
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m32-probe";
        Directory.CreateDirectory(dir);
        string tag = Environment.GetCommandLineArgs().Length > 1 ? Environment.GetCommandLineArgs()[1] : "150";
        int width = Environment.GetCommandLineArgs().Length > 2 ? int.Parse(Environment.GetCommandLineArgs()[2]) : 1420;
        float factor = tag == "150" ? 1.5f : tag == "125" ? 1.25f : tag == "90" ? 0.9f : 1f;
        float old = UiScale.Factor;
        _tag = tag;
        UiScale.Set(factor);
        try
        {
            _form = new MainForm();
            _form.ClientSize = new Size(width, 900);
            _form.ShowInTaskbar = false;
            _form.Location = new Point(-5000, 0);
            _form.Show();
            Application.DoEvents();
            CheckStart();
            Shot(Path.Combine(dir, "m32-start-"+tag+".png"));

            var newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
            var buildRibbon = typeof(MainForm).GetMethod("BuildRibbon", BindingFlags.Instance | BindingFlags.NonPublic);
            _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

            newDoc.Invoke(_form, new object[] { EditorKind.Doc });
            RunTabs("m32-doc", buildRibbon, dir, tag);
            newDoc.Invoke(_form, new object[] { EditorKind.Sheet });
            RunTabs("m32-sheet", buildRibbon, dir, tag);
            buildRibbon.Invoke(_form, new object[] { 3 });
            Application.DoEvents();
            Shot(Path.Combine(dir, "m32-sheet-data-" + tag + ".png"));
            newDoc.Invoke(_form, new object[] { EditorKind.Slide });
            RunTabs("m32-slide", buildRibbon, dir, tag);
            buildRibbon.Invoke(_form, new object[] { 2 });
            Application.DoEvents();
            Shot(Path.Combine(dir, "m32-slide-insert-" + tag + ".png"));
            newDoc.Invoke(_form, new object[] { EditorKind.Mail });
            RunTabs("m32-mail", buildRibbon, dir, tag);
            newDoc.Invoke(_form, new object[] { EditorKind.Notes });
            RunTabs("m32-notes", buildRibbon, dir, tag);
            newDoc.Invoke(_form, new object[] { EditorKind.Database });
            RunTabs("m32-database", buildRibbon, dir, tag);
            newDoc.Invoke(_form, new object[] { EditorKind.Publisher });
            RunTabs("m32-pub", buildRibbon, dir, tag);
            Console.WriteLine("M32 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        }
        finally
        {
            if (_form != null) { _form.Close(); _form.Dispose(); }
            UiScale.Set(old);
        }
        Environment.Exit(_fail == 0 ? 0 : 1);
    }

    private static void Shot(string path)
    {
        Application.DoEvents();
        using (var b = new Bitmap(_form.Width, _form.Height))
        {
            _form.DrawToBitmap(b, new Rectangle(0, 0, b.Width, b.Height));
            b.Save(path);
        }
    }
}


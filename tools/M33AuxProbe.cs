using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.UI;
using NovaOffice.Ai;
using NovaOffice.Resources;

internal static class M33AuxProbe
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m33-probe";
        Directory.CreateDirectory(dir);
        string tag = Environment.GetCommandLineArgs().Length > 1 ? Environment.GetCommandLineArgs()[1] : "150";
        float factor = tag == "150" ? 1.5f : tag == "125" ? 1.25f : tag == "90" ? 0.9f : 1f;
        float old = UiScale.Factor;
        UiScale.Set(factor);
        try
        {
            Shot(dir, tag, "about", new AboutForm());
            Shot(dir, tag, "template", new TemplateLibraryForm());
            Shot(dir, tag, "ai", new AiStudioForm());
            var ctor = typeof(CommandPalette).GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic,
                null, new[] { typeof(List<CommandDef>) }, null);
            Shot(dir, tag, "palette", (Form)ctor.Invoke(new object[] { new List<CommandDef>() }));
        }
        finally { UiScale.Set(old); }
    }

    private static void Shot(string dir, string tag, string name, Form form)
    {
        form.StartPosition = FormStartPosition.Manual;
        form.Location = new Point(-6000, 0);
        form.ShowInTaskbar = false;
        form.Show();
        Application.DoEvents();
        System.Threading.Thread.Sleep(250);
        Application.DoEvents();
        using (var b = new Bitmap(form.Width, form.Height))
        {
            form.DrawToBitmap(b, new Rectangle(0, 0, b.Width, b.Height));
            b.Save(Path.Combine(dir, "m33-" + name + "-" + tag + ".png"));
        }
        Console.WriteLine("m33-" + name + "-" + tag + " " + form.Width + "x" + form.Height);
        CheckForm(name + "-" + tag, form);
        form.Close();
        form.Dispose();
    }

    private static void CheckForm(string name, Form form)
    {
        bool ok = true;
        string detail = "";
        foreach (Control c in form.Controls)
            if (c.Left < 0 || c.Top < 0 || c.Right > form.ClientSize.Width + 1 || c.Bottom > form.ClientSize.Height + 1)
            {
                ok = false;
                detail += " control " + c.GetType().Name + " " + c.Bounds + ";";
            }
        foreach (FieldInfo f in form.GetType().GetFields(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public))
        {
            if (f.FieldType == typeof(Rectangle))
            {
                var r = (Rectangle)f.GetValue(form);
                if (r.Width > 0 && r.Height > 0 && (r.Left < 0 || r.Top < 0 || r.Right > form.ClientSize.Width + 1 || r.Bottom > form.ClientSize.Height + 1))
                {
                    ok = false;
                    detail += " " + f.Name + " " + r + ";";
                }
            }
            else if (f.FieldType == typeof(Rectangle[]))
            {
                var rs = (Rectangle[])f.GetValue(form);
                if (rs == null) continue;
                for (int i = 0; i < rs.Length; i++)
                {
                    var r = rs[i];
                    if (r.Width > 0 && r.Height > 0 && (r.Left < 0 || r.Top < 0 || r.Right > form.ClientSize.Width + 1 || r.Bottom > form.ClientSize.Height + 1))
                    {
                        ok = false;
                        detail += " " + f.Name + "[" + i + "] " + r + ";";
                    }
                }
            }
        }
        Console.WriteLine("m33-check-" + name + " " + (ok ? "PASS" : "FAIL " + detail));
    }
}

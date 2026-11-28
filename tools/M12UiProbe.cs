using System;
using System.Collections;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;

internal static class M12UiProbe
{
    private static int _fail;
    private static MethodInfo _execute;
    private static MethodInfo _newDoc;
    private static MainForm _form;
    private static IList _editors;

    private static void Try(string id)
    {
        try { _execute.Invoke(_form, new object[] { id }); Console.WriteLine("PASS UI " + id); }
        catch (Exception ex)
        {
            _fail++;
            Exception real = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
            Console.WriteLine("FAIL UI " + id + " :: " + real.GetType().Name + ": " + real.Message);
        }
    }

    private static IEditor Active { get { return (IEditor)_editors[_editors.Count - 1]; } }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m12-probe";
        Directory.CreateDirectory(dir);
        _form = new MainForm();
        _form.ClientSize = new Size(1280, 820);
        _form.ShowInTaskbar = false;
        _form.Location = new Point(-4000, 0);
        _form.Show();
        Application.DoEvents();

        Shot(Path.Combine(dir, "m12-start.png"));
        _execute = typeof(MainForm).GetMethod("Execute", BindingFlags.Instance | BindingFlags.NonPublic);
        _newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

        string[] kinds = { "Doc", "Sheet", "Slide", "Mail", "Notes", "Database", "Publisher" };
        foreach (string k in kinds)
        {
            _newDoc.Invoke(_form, new object[] { Enum.Parse(typeof(EditorKind), k) });
            Application.DoEvents();
            IEditor ed = Active;
            Console.WriteLine("KIND " + k + " :: " + ed.StatusInfo + " :: " + ed.SuggestedExt);
            if (k == "Notes")
            {
                Try("notebold"); Try("notebullet"); Try("notepageadd");
            }
            else if (k == "Database")
            {
                Try("dbaddrow"); Try("dbsort");
            }
            else if (k == "Publisher")
            {
                Try("pubrect"); Try("pubfront"); Try("pubbold");
            }
            Application.DoEvents();
            Shot(Path.Combine(dir, "m12-" + k.ToLowerInvariant() + ".png"));
            string save = Path.Combine(dir, "m12-" + k.ToLowerInvariant() + ed.SuggestedExt);
            try
            {
                ed.SaveTo(save);
                Console.WriteLine("PASS SAVE " + k + " :: " + new FileInfo(save).Length);
                if (k != "Doc" && k != "Sheet" && k != "Slide")
                {
                    var fresh = NewEditor(k);
                    fresh.LoadFile(save);
                    Console.WriteLine("PASS RELOAD " + k + " :: " + fresh.StatusInfo);
                }
            }
            catch (Exception ex) { _fail++; Console.WriteLine("FAIL SAVE " + k + " :: " + ex.Message); }
        }
        _form.Close();
        Console.WriteLine("M12 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }

    private static IEditor NewEditor(string kind)
    {
        var m = typeof(MainForm).GetMethod("MakeEditor", BindingFlags.Instance | BindingFlags.NonPublic);
        return (IEditor)m.Invoke(_form, new object[] { Enum.Parse(typeof(EditorKind), kind) });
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


using System;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;

internal static class M8UiProbe
{
    private static int _fail;
    private static MethodInfo _execute;
    private static MainForm _form;

    private static void Try(string id)
    {
        try
        {
            _execute.Invoke(_form, new object[] { id });
            Console.WriteLine("PASS UI " + id);
        }
        catch (Exception ex)
        {
            _fail++;
            Exception real = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
            Console.WriteLine("FAIL UI " + id + " :: " + real.GetType().Name + ": " + real.Message);
        }
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        _form = new MainForm();
        _form.ClientSize = new System.Drawing.Size(1200, 760);
        _form.ShowInTaskbar = false;
        _form.Location = new System.Drawing.Point(-4000, 0);
        _form.Show();
        Application.DoEvents();

        _execute = typeof(MainForm).GetMethod("Execute", BindingFlags.Instance | BindingFlags.NonPublic);
        var newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var kindType = typeof(NovaOffice.Core.EditorKind);

        foreach (string kindName in new string[] { "Doc", "Sheet", "Slide" })
        {
            object kind = Enum.Parse(kindType, kindName);
            newDoc.Invoke(_form, new object[] { kind });
            Application.DoEvents();
            Console.WriteLine("== " + kindName + " ==");

            if (kindName == "Doc")
            {
                foreach (string id in new string[] { "bold", "italic", "underline", "strike", "alignleft", "aligncenter", "alignright", "justify", "bullet", "copy", "cut", "paste", "selectall", "zoomin", "zoomout", "resetzoom", "undo", "redo" })
                    Try(id);
            }
            else if (kindName == "Sheet")
            {
                Try("newsheet");
                Try("insertrow");
                Try("insertcol");
                Try("merge");
                Try("unmerge");
                Try("freeze");
                Try("unfreeze");
                Try("bold");
                Try("italic");
                Try("alignleft");
                Try("aligncenter");
                Try("alignright");
                Try("sortasc");
                Try("sortdesc");
                Try("clearvalidation");
                Try("sum");
                Try("avg");
                Try("autofit");
                Try("selectall");
                Try("copy");
                Try("cut");
                Try("paste");
            }
            else
            {
                foreach (string id in new string[] { "addslide", "layout", "transition", "dupslide", "fontup", "fontdown", "bold", "italic", "text", "rect", "ellipse", "line", "copyshape", "pasteshape", "front", "sendback", "duplicate", "bg", "delete", "zoomin", "zoomout", "resetzoom" })
                    Try(id);
            }
        }

        _form.Dispose();
        Console.WriteLine("FAILCOUNT=" + _fail);
    }
}

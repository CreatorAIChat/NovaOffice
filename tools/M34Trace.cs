using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;

internal static class M34Trace
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        UiScale.Set(1f);
        var f = new MainForm();
        f.ClientSize = new Size(1380, 900);
        f.ShowInTaskbar = false;
        f.Location = new Point(-5000, 0);
        Console.WriteLine("show");
        f.Show();
        Application.DoEvents();
        Console.WriteLine("shown");
        var newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var build = typeof(MainForm).GetMethod("BuildRibbon", BindingFlags.Instance | BindingFlags.NonPublic);
        Console.WriteLine("newdoc");
        newDoc.Invoke(f, new object[] { EditorKind.Doc });
        Console.WriteLine("newdoc done");
        Application.DoEvents();
        Console.WriteLine("events done");
        for (int i = 0; i < 5; i++)
        {
            Console.WriteLine("tab " + i);
            build.Invoke(f, new object[] { i });
            Console.WriteLine("tab done " + i);
            Application.DoEvents();
        }
        Console.WriteLine("exit");
        f.Close();
    }
}

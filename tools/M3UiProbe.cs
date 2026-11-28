using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Doc;

internal static class M3UiProbe
{
    private static void Save(Control c, string path)
    {
        var bmp = new Bitmap(c.Width, c.Height);
        c.DrawToBitmap(bmp, new Rectangle(0, 0, c.Width, c.Height));
        bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        bmp.Dispose();
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        var doc = new DocEditor();
        doc.Size = new Size(1220, 800);
        doc.LoadFile(@"E:\NovaOffice\tools\m3-table-test.docx");
        DTable table = null;
        foreach (var p in doc.Model.Paras) if (p.Table != null) { table = p.Table; break; }
        if (table == null) throw new Exception("table not loaded");
        var m = doc.GetType().GetMethod("StartTableEdit", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
        m.Invoke(doc, new object[] { table, 1, 2, 3 });
        doc.Invalidate();
        Save(doc, @"E:\NovaOffice\docs\screenshot-doc-m3.png");
        Console.WriteLine("M3 UI captured, table=" + table.Rows + "x" + table.Cols);

        var editor = new DocEditor();
        editor.Size = new Size(1220, 800);
        editor.NewBlank();
        editor.InsertTable(3, 3);
        DTable et = null;
        foreach (var p in editor.Model.Paras) if (p.Table != null) et = p.Table;
        if (et == null) throw new Exception("insert table failed");
        var start = editor.GetType().GetMethod("StartTableEdit", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
        start.Invoke(editor, new object[] { et, 0, 0, 0 });
        var ins = editor.GetType().GetMethod("InsertTableChar", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
        ins.Invoke(editor, new object[] { "NOVA" });
        ins.Invoke(editor, new object[] { " TABLE" });
        if (et.Get(0, 0) != "NOVA TABLE") throw new Exception("typing failed: " + et.Get(0, 0));
        editor.TableInsertRow();
        editor.TableInsertCol();
        if (et.Rows != 4 || et.Cols != 4) throw new Exception("resize failed: " + et.Rows + "x" + et.Cols);
        Console.WriteLine("M3 inline edit PASS: " + et.Get(0, 0) + " / " + et.Rows + "x" + et.Cols);
    }
}

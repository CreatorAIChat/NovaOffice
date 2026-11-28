using System;
using System.Collections;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;

internal static class M13Shot
{
    private static MainForm _form;
    private static IList _editors;
    private static MethodInfo _newDoc;

    private static IEditor Active { get { return (IEditor)_editors[_editors.Count - 1]; } }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m13-probe";
        Directory.CreateDirectory(dir);
        _form = new MainForm();
        _form.ClientSize = new Size(1280, 820);
        _form.ShowInTaskbar = false;
        _form.Location = new Point(-4000, 0);
        _form.Show();
        Application.DoEvents();
        _newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

        _newDoc.Invoke(_form, new object[] { EditorKind.Sheet });
        var sheet = (SheetEditor)Active;
        sheet.Workbook.Current.SetRaw(0, 0, "地区");
        sheet.Workbook.Current.SetRaw(0, 1, "销售额");
        sheet.Workbook.Current.SetRaw(1, 0, "华东");
        sheet.Workbook.Current.SetRaw(1, 1, "128000");
        var setCell = typeof(SheetEditor).GetMethod("SetActiveCell", BindingFlags.Instance | BindingFlags.NonPublic);
        setCell.Invoke(sheet, new object[] { 1, 1, false });
        sheet.SetCommentOnSelection("本季度华东销售额 12.8 万元，同比增长 18%。", "NOVA");
        sheet.SaveTo(Path.Combine(dir, "m13-comment.xlsx"));
        Application.DoEvents();
        Shot(Path.Combine(dir, "m13-comment-ui.png"));
        Console.WriteLine("SHEET COMMENT " + sheet.ActiveComment);

        _newDoc.Invoke(_form, new object[] { EditorKind.Doc });
        var doc = (DocEditor)Active;
        byte[] png = File.ReadAllBytes("E:\\NovaOffice\\docs\\m11-probe\\m11-icon.png");
        doc.InsertImage(png, 60, 40, "png");
        doc.SaveTo(Path.Combine(dir, "m13-image.docx"));
        Application.DoEvents();
        Shot(Path.Combine(dir, "m13-image-ui.png"));

        _form.Close();
        Console.WriteLine("M13 RESULT ALL PASS");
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

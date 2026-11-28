using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice.Sheet;

internal static class M19ChartDragProbe
{
    private static int _fail;
    private static SheetEditor _ed;
    private static MethodInfo _down, _move, _up;

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void Mouse(MethodInfo method, int x, int y, MouseButtons button)
    {
        var args = new MouseEventArgs(button, 1, x, y, 0);
        method.Invoke(_ed, new object[] { args });
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        _ed = new SheetEditor();
        _ed.Size = new Size(1280, 820);
        _ed.CreateControl();
        _ed.LoadFile("E:\\NovaOffice\\docs\\m15-probe\\m15-chart.xlsx");
        Application.DoEvents();

        _down = typeof(SheetEditor).GetMethod("OnMouseDown", BindingFlags.Instance | BindingFlags.NonPublic);
        _move = typeof(SheetEditor).GetMethod("OnMouseMove", BindingFlags.Instance | BindingFlags.NonPublic);
        _up = typeof(SheetEditor).GetMethod("OnMouseUp", BindingFlags.Instance | BindingFlags.NonPublic);

        var ch = _ed.Workbook.Current.Charts[0];
        var rect = _ed.ChartScreenRect(ch);
        int oldCol = ch.AnchorCol, oldRow = ch.AnchorRow;
        Mouse(_down, rect.X + rect.Width / 2, rect.Y + 30, MouseButtons.Left);
        Application.DoEvents();
        Check(_ed.ActiveChart == ch, "CHART_SELECT", _ed.ActiveChart == null ? "null" : _ed.ActiveChart.Title);
        Mouse(_move, rect.X + rect.Width / 2 + 120, rect.Y + 30 + 40, MouseButtons.Left);
        Mouse(_up, rect.X + rect.Width / 2 + 120, rect.Y + 30 + 40, MouseButtons.None);
        Application.DoEvents();
        Check(ch.AnchorCol != oldCol || ch.AnchorRow != oldRow, "CHART_MOVE", oldRow + "," + oldCol + " -> " + ch.AnchorRow + "," + ch.AnchorCol);

        var rect2 = _ed.ChartScreenRect(ch);
        int oldW = ch.Width, oldH = ch.Height;
        Mouse(_down, rect2.Right - 5, rect2.Bottom - 5, MouseButtons.Left);
        Application.DoEvents();
        Mouse(_move, rect2.Right + 95, rect2.Bottom + 55, MouseButtons.Left);
        Mouse(_up, rect2.Right + 95, rect2.Bottom + 55, MouseButtons.None);
        Application.DoEvents();
        Check(ch.Width > oldW && ch.Height > oldH, "CHART_RESIZE", oldW + "x" + oldH + " -> " + ch.Width + "x" + ch.Height);

        string dir = "E:\\NovaOffice\\docs\\m19-probe";
        Directory.CreateDirectory(dir);
        using (var b = new Bitmap(_ed.Width, _ed.Height))
        {
            _ed.DrawToBitmap(b, new Rectangle(0, 0, b.Width, b.Height));
            b.Save(Path.Combine(dir, "m19-chart-drag.png"));
        }
        string path = Path.Combine(dir, "m19-chart-drag.xlsx");
        _ed.SaveTo(path);
        var back = XlsxIO.Load(path);
        var c2 = back.Current.Charts[0];
        Check(c2.AnchorCol == ch.AnchorCol && c2.Width == ch.Width && c2.Height == ch.Height, "CHART_GEOM_SAVE",
            c2.AnchorRow + "," + c2.AnchorCol + " " + c2.Width + "x" + c2.Height);
        Console.WriteLine("M19 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}


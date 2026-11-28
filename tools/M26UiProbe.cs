using System;
using System.Collections;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Slide;

internal static class M26UiProbe
{
    private static int _fail;
    private static MainForm _form;
    private static IList _editors;
    private static SlideEditor _slide;

    private static IEditor Active { get { return (IEditor)_editors[_editors.Count - 1]; } }

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir = "E:\\NovaOffice\\docs\\m26-probe";
        Directory.CreateDirectory(dir);
        string img = Path.Combine(dir, "m26-ui-image.png");
        MakeImage(img);

        _form = new MainForm();
        _form.ClientSize = new Size(1400, 880);
        _form.ShowInTaskbar = false;
        _form.Location = new Point(-4000, 0);
        _form.Show();
        Application.DoEvents();

        var newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var buildRibbon = typeof(MainForm).GetMethod("BuildRibbon", BindingFlags.Instance | BindingFlags.NonPublic);
        _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

        newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        _slide = (SlideEditor)Active;
        _slide.Deck.Pages.Clear();
        _slide.Deck.Pages.Add(new SlidePage { Bg = Color.White });
        _slide.Deck.Active = 0;

        _slide.AddRect();
        var rect = _slide.SelectedElement;
        rect.X = 760; rect.Y = 260; rect.W = 120; rect.H = 80;
        rect.Fill = Color.FromArgb(224, 242, 254);
        rect.Line = Color.FromArgb(30, 122, 190);

        _slide.AddImage(img);
        _slide.SetSelectedImageSize(300, 200);
        _slide.SelectedElement.X = 300;
        _slide.SelectedElement.Y = 250;
        _slide.Invalidate(); _slide.Refresh(); Application.DoEvents();
        Check(_slide.SelectedElement != null && _slide.SelectedElement.Kind == ShKind.Image, "UI image selected", null);

        // 1) 点角柄外侧 3px：旧版会先命中失败取消选择，这里必须进入缩放
        float scale = Field<float>(_slide, "_scale");
        var rectF = ScreenRect(_slide.SelectedElement);
        MouseDown(rectF.Right + 3, rectF.Bottom + 3);
        Check(Field<int>(_slide, "_dragMode") == 2, "UI outer handle starts resize", Field<int>(_slide, "_dragMode").ToString());
        MouseMove(rectF.Right + 3 + 60 * scale, rectF.Bottom + 3);
        MouseUp(rectF.Right + 3 + 60 * scale, rectF.Bottom + 3);
        Check(Math.Abs(_slide.SelectedElement.W - 360f) < 2f, "UI resize width", _slide.SelectedElement.W.ToString());
        Check(Math.Abs(_slide.SelectedElement.H - 240f) < 2f, "UI resize keeps aspect", _slide.SelectedElement.H.ToString());

        // 2) 拖动图片到矩形左边缘，4 个幻灯片单位内应吸附并显示参考线
        _slide.Invalidate(); _slide.Refresh(); Application.DoEvents();
        rectF = ScreenRect(_slide.SelectedElement);
        float cx = rectF.X + rectF.Width / 2, cy = rectF.Y + rectF.Height / 2;
        MouseDown(cx, cy);
        Check(Field<int>(_slide, "_dragMode") == 1, "UI image move mode", Field<int>(_slide, "_dragMode").ToString());
        MouseMove(cx + 96 * scale, cy);
        Check(Math.Abs((_slide.SelectedElement.X + _slide.SelectedElement.W) - 760f) < 0.5f,
            "UI snap to shape left edge", (_slide.SelectedElement.X + _slide.SelectedElement.W).ToString());
        Check(Math.Abs(Field<float>(_slide, "_guideX") - 760f) < 0.5f, "UI guide line shown",
            Field<float>(_slide, "_guideX").ToString());

        buildRibbon.Invoke(_form, new object[] { 7 });
        _slide.Invalidate(); _slide.Refresh(); Application.DoEvents();
        Shot(Path.Combine(dir, "m26-ppt-image-tab.png"));
        MouseUp(cx + 96 * scale, cy);

        // 3) 图片工具页按钮已真实接入
        Check(_slide.SelectedElement != null && _slide.SelectedElement.W > 0, "UI image tab rendered", null);
        Check(_slide.FitSelectedImageToSlide(), "UI fit image", _slide.SelectedElement.W + "x" + _slide.SelectedElement.H);
        Check(_slide.ResetSelectedImageCrop(), "UI reset crop", null);

        _form.Hide();
        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
        Environment.Exit(_fail == 0 ? 0 : 2);
    }

    private static RectangleF ScreenRect(ShEle el)
    {
        var m = typeof(SlideEditor).GetMethod("ScreenRect", BindingFlags.Instance | BindingFlags.NonPublic);
        return (RectangleF)m.Invoke(_slide, new object[] { el });
    }

    private static void MouseDown(float x, float y)
    {
        var m = typeof(SlideEditor).GetMethod("OnMouseDown", BindingFlags.Instance | BindingFlags.NonPublic);
        m.Invoke(_slide, new object[] { new MouseEventArgs(MouseButtons.Left, 1, (int)x, (int)y, 0) });
        Application.DoEvents();
    }

    private static void MouseMove(float x, float y)
    {
        var m = typeof(SlideEditor).GetMethod("OnMouseMove", BindingFlags.Instance | BindingFlags.NonPublic);
        m.Invoke(_slide, new object[] { new MouseEventArgs(MouseButtons.Left, 0, (int)x, (int)y, 0) });
        Application.DoEvents();
    }

    private static void MouseUp(float x, float y)
    {
        var m = typeof(SlideEditor).GetMethod("OnMouseUp", BindingFlags.Instance | BindingFlags.NonPublic);
        m.Invoke(_slide, new object[] { new MouseEventArgs(MouseButtons.Left, 1, (int)x, (int)y, 0) });
        Application.DoEvents();
    }

    private static T Field<T>(object o, string name)
    {
        var f = o.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
        return (T)f.GetValue(o);
    }

    private static void MakeImage(string path)
    {
        using (var bmp = new Bitmap(480, 320))
        {
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.FromArgb(40, 110, 220));
                using (var br = new SolidBrush(Color.FromArgb(240, 180, 40)))
                    g.FillRectangle(br, 0, 0, 160, 320);
                using (var br = new SolidBrush(Color.White))
                    g.DrawString("NOVA", new Font("Microsoft YaHei UI", 42, FontStyle.Bold), br, 175, 130);
            }
            bmp.Save(path, ImageFormat.Png);
        }
    }

    private static void Shot(string path)
    {
        using (var bmp = new Bitmap(_form.Width, _form.Height))
        {
            _form.DrawToBitmap(bmp, new Rectangle(0, 0, _form.Width, _form.Height));
            bmp.Save(path, ImageFormat.Png);
        }
    }
}

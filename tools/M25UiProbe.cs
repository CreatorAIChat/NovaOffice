using System;
using System.Collections;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Slide;

internal static class M25UiProbe
{
    private static int _fail;
    private static MainForm _form;
    private static IList _editors;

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
        string dir = "E:\\NovaOffice\\docs\\m25-probe";
        Directory.CreateDirectory(dir);
        _form = new MainForm();
        _form.ClientSize = new Size(1400, 880);
        _form.ShowInTaskbar = false;
        _form.Location = new Point(-4000, 0);
        _form.Show();
        Application.DoEvents();

        var newDoc = typeof(MainForm).GetMethod("NewDocument", BindingFlags.Instance | BindingFlags.NonPublic);
        var buildRibbon = typeof(MainForm).GetMethod("BuildRibbon", BindingFlags.Instance | BindingFlags.NonPublic);
        _editors = (IList)typeof(MainForm).GetField("_editors", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(_form);

        // Word：自动目录
        newDoc.Invoke(_form, new object[] { EditorKind.Doc });
        Application.DoEvents();
        var doc = (DocEditor)Active;
        doc.Model.Paras.Clear();
        AddPara(doc, "NOVA 1.12 自动目录与跨应用表格", "标题 1", 22, true);
        AddPara(doc, "第一章 快速开始", "标题 2", 15, true);
        for (int i = 0; i < 30; i++) AddPara(doc, "正文段落 " + (i + 1) + "：目录页码由当前排版实时计算。", "正文", 11, false);
        AddPara(doc, "第二章 表格与图片", "标题 2", 15, true);
        AddPara(doc, "2.1 从 Excel 粘贴表格", "标题 3", 12, true);
        int n = doc.GenerateTableOfContents();
        Check(n == 4, "DOC_UI toc headings", n.ToString());
        Check(doc.TocEntryCount == 4, "DOC_UI toc entries", doc.TocEntryCount.ToString());
        buildRibbon.Invoke(_form, new object[] { 1 });
        typeof(DocEditor).GetField("_layoutDirty", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(doc, true);
        doc.Invalidate(); doc.Refresh(); Application.DoEvents();
        Shot(Path.Combine(dir, "m25-doc-toc.png"));
        buildRibbon.Invoke(_form, new object[] { 2 });
        Application.DoEvents();
        Shot(Path.Combine(dir, "m25-doc-toc-buttons.png"));

        // PPT：图片裁剪
        newDoc.Invoke(_form, new object[] { EditorKind.Slide });
        Application.DoEvents();
        var slide = (SlideEditor)Active;
        string img = Path.Combine(dir, "m25-image.png");
        if (!File.Exists(img))
        {
            using (var bmp = new Bitmap(480, 320))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.FromArgb(40, 110, 220));
                    using (var br = new SolidBrush(Color.FromArgb(240, 180, 40)))
                        g.FillRectangle(br, 0, 0, 190, 320);
                    using (var br = new SolidBrush(Color.FromArgb(255, 255, 255)))
                        g.DrawString("NOVA", new Font("Microsoft YaHei UI", 28, FontStyle.Bold), br, 210, 120);
                }
                bmp.Save(img, ImageFormat.Png);
            }
        }
        slide.AddImage(img);
        if (slide.SelectedElement != null)
        {
            slide.SelectedElement.X = 700f;
            slide.SelectedElement.Y = 320f;
            slide.SelectedElement.W = 440f;
            slide.SelectedElement.H = 293f;
        }
        bool crop = slide.SetSelectedImageCrop(0.42f, 0.08f, 0.08f, 0.08f);
        Check(crop, "PPT_UI crop applied", slide.SelectedElement == null ? "null" : slide.SelectedElement.CropLeft.ToString());
        buildRibbon.Invoke(_form, new object[] { 2 });
        slide.Invalidate(); slide.Refresh(); Application.DoEvents();
        Shot(Path.Combine(dir, "m25-ppt-crop.png"));

        _form.Hide();
        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILED " + _fail));
        Environment.Exit(_fail == 0 ? 0 : 2);
    }

    private static void AddPara(DocEditor doc, string text, string style, float size, bool bold)
    {
        var p = new DPara { StyleName = style };
        p.Runs.Add(new DRun { Text = text, Size = size, Bold = bold, Color = Color.FromArgb(28, 31, 38) });
        doc.Model.Paras.Add(p);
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

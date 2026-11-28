using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class M2UiProbe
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
        Console.WriteLine("ASM=" + typeof(SheetEditor).Assembly.Location);

        var sheet = new SheetEditor();
        sheet.Size = new Size(1220, 800);
        sheet.NewBlank();
        var sh = sheet.Workbook.Current;
        string[] headers = { "区域", "一季度", "二季度", "三季度", "四季度", "全年" };
        for (int i = 0; i < headers.Length; i++) sh.SetRaw(0, i, headers[i]);
        sh.MergeCells(0, 0, 1, 5);
        sh.SetRaw(0, 0, "NOVA OFFICE · 2026 年度经营看板（合并标题 + 冻结表头）");
        sh.Get(0, 0, true).Style.Bold = true;
        sh.Get(0, 0, true).Style.Align = CellAlign.Center;
        sh.Get(0, 0, true).Style.Bg = Color.FromArgb(228, 250, 242);
        string[] regions = { "华南", "华东", "华北", "西部" };
        for (int r = 0; r < regions.Length; r++)
        {
            sh.SetRaw(r + 2, 0, regions[r]);
            for (int c = 1; c <= 4; c++) sh.SetRaw(r + 2, c, ((r + 1) * 1000 + c * 137).ToString());
            sh.SetRaw(r + 2, 5, "=SUM(B" + (r + 3) + ":E" + (r + 3) + ")");
            sh.Get(r + 2, 5, true).Style.Bold = true;
        }
        sh.SetRaw(6, 0, "合计");
        for (int c = 1; c <= 5; c++)
        {
            string col = SheetUtil.ColumnName(c);
            sh.SetRaw(6, c, "=SUM(" + col + "3:" + col + "6)");
            sh.Get(6, c, true).Style.Bold = true;
            sh.Get(6, c, true).Style.Bg = Color.FromArgb(244, 246, 249);
        }
        sh.SetRaw(8, 0, "提示：标题为 A1:F2 合并单元格；第 3 行以上冻结；金额列使用 SUM 公式。");
        sh.FreezeRows = 2;
        sh.FreezeCols = 0;
        SetField(sheet, "_scrollY", 90);
        SetField(sheet, "_scrollX", 50);
        sheet.Invalidate();
        Save(sheet, @"E:\NovaOffice\docs\screenshot-sheet-m2.png");

        var slide = new SlideEditor();
        slide.Size = new Size(1220, 800);
        slide.NewBlank();
        var page = slide.Deck.Current;
        page.Elements.Clear();
        var png = File.ReadAllBytes(@"E:\NovaOffice\tools\sample-image.png");
        page.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 70, Y = 60, W = 120, H = 6, Fill = Theme.Accent, Line = Color.Transparent });
        page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 68, Y = 84, W = 600, H = 70, Text = "图片对象与媒体部件", FontSize = 42, Bold = true, Color = Theme.Ink });
        page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 72, Y = 158, W = 520, H = 50, Text = "插入 PNG → 写入 ppt/media → PPTX 往返还原", FontSize = 18, Color = Color.FromArgb(110, 116, 126) });
        page.Elements.Add(new ShEle { Kind = ShKind.Image, X = 640, Y = 180, W = 480, H = 270, ImageData = png, ImageExt = "png", ImageName = "样张" });
        page.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 72, Y = 280, W = 500, H = 260, Fill = Color.FromArgb(246, 249, 252), Line = Color.FromArgb(220, 226, 234) });
        page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 306, W = 452, H = 50, Text = "M2 新增能力", FontSize = 26, Bold = true, Color = Theme.AccentDark });
        page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 362, W = 452, H = 150, Text = "· 幻灯片图片对象\n· PPTX image relationship\n· .nvppt 内嵌 Base64 快照\n· Excel 合并单元格 / SUMIF / VLOOKUP", FontSize = 17, Color = Color.FromArgb(50, 56, 66) });
        SetField(slide, "_sel", 3);
        slide.Invalidate();
        Save(slide, @"E:\NovaOffice\docs\screenshot-slide-m2.png");
        Console.WriteLine("M2 UI captured");
    }

    private static void SetField(object o, string name, object value)
    {
        var f = o.GetType().GetField(name, System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
        if (f != null) f.SetValue(o, value);
    }
}

using System;
using System.Drawing;
using System.IO;
using NovaOffice.Slide;

internal static class M22PptProbe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static void Main()
    {
        string dir = "E:\\NovaOffice\\docs\\m22-probe";
        Directory.CreateDirectory(dir);
        var deck = new Deck();
        deck.Master.Find("title").X = 120;
        deck.Master.Find("title").Y = 180;
        deck.Master.Find("title").FontSize = 48;
        var page = new SlidePage { Bg = Color.White };
        deck.Pages.Clear();
        deck.Pages.Add(page);

        var ed = new NovaOffice.Slide.SlideEditor();
        // 模型层直接构造，避免无窗口控件初始化。

        var title = new ShEle
        {
            Kind = ShKind.Text, Placeholder = "title", Text = "NOVA 母版继承", X = 120, Y = 180, W = 1088, H = 130,
            FontSize = 48, Bold = true, Color = Color.FromArgb(24, 26, 30)
        };
        page.Elements.Add(title);
        var sa = new ShEle
        {
            Kind = ShKind.SmartArt, X = 180, Y = 340, W = 880, H = 300,
            SmartLayout = SmartLayoutKind.Process, SmartAccent = Color.FromArgb(64, 132, 255)
        };
        sa.SmartItems.Add("调研"); sa.SmartItems.Add("设计"); sa.SmartItems.Add("开发"); sa.SmartItems.Add("交付");
        page.Elements.Add(sa);
        page.Animations.Add(new SlideAnim { Element = 1, Effect = AnimEffect.Fade, DelayMs = 0, DurationMs = 600 });

        string nv = Path.Combine(dir, "m22-deck.nvppt");
        DeckIO.Save(deck, nv);
        var back = DeckIO.Load(nv);
        Check(back.Master.Find("title") != null && Math.Abs(back.Master.Find("title").X - 120) < 0.1, "NV_MASTER", "x=" + back.Master.Find("title").X);
        Check(back.Pages[0].Elements.Count == 2 && back.Pages[0].Elements[1].SmartItems.Count == 4, "NV_SMARTART",
            back.Pages[0].Elements.Count + " / " + (back.Pages[0].Elements[1].Kind == ShKind.SmartArt ? back.Pages[0].Elements[1].SmartItems.Count : -1).ToString());
        Check(back.Pages[0].Elements[0].Placeholder == "title", "NV_PH", back.Pages[0].Elements[0].Placeholder);

        string pptx = Path.Combine(dir, "m22-smartart.pptx");
        PptxIO.Save(deck, pptx);
        var rb = PptxIO.Load(pptx);
        Check(Math.Abs(rb.Master.Find("title").X - 120) < 0.1 && Math.Abs(rb.Master.Find("title").FontSize - 48) < 0.1,
            "PPT_MASTER", "x=" + rb.Master.Find("title").X + " size=" + rb.Master.Find("title").FontSize);
        var rp = rb.Pages[0];
        Check(rp.Elements.Count == 2, "PPT_SHAPES", rp.Elements.Count.ToString());
        ShEle rsa = null;
        foreach (var e in rp.Elements) if (e.Kind == ShKind.SmartArt) rsa = e;
        Check(rsa != null && rsa.SmartItems.Count == 4 && rsa.SmartLayout == SmartLayoutKind.Process, "PPT_SMARTART",
            rsa == null ? "none" : rsa.SmartLayout + "/" + rsa.SmartItems.Count);
        ShEle rph = null;
        foreach (var e in rp.Elements) if (e.Placeholder == "title") rph = e;
        Check(rph != null && Math.Abs(rph.X - 120) < 2, "PPT_PLACEHOLDER", rph == null ? "none" : rph.X.ToString());
        Check(rb.Pages[0].Animations.Count == 1, "PPT_ANIM", rb.Pages[0].Animations.Count.ToString());

        Console.WriteLine("M22 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}

using System;
using System.IO;
using NovaOffice.Slide;

public static class PptImageProbe
{
    static void Check(string name, object actual, object expected)
    {
        string a = Convert.ToString(actual), e = Convert.ToString(expected);
        if (a == e) Console.WriteLine("PASS " + name + " = " + a);
        else { fail++; Console.WriteLine("FAIL " + name + " expected [" + e + "] got [" + a + "]"); }
    }
    static int fail = 0;

    public static int Main()
    {
        var deck = Deck.CreateEmpty();
        var png = File.ReadAllBytes(@"E:\NovaOffice\tools\sample-image.png");
        deck.Current.Elements.Add(new ShEle
        {
            Kind = ShKind.Image, X = 300, Y = 240, W = 640, H = 360,
            ImageData = png, ImageExt = "png", ImageName = "测试图片"
        });
        byte[] pptx = PptxIO.ToBytes(deck);
        File.WriteAllBytes(@"E:\NovaOffice\tools\ppt-image-test.pptx", pptx);
        Console.WriteLine("PPTX bytes=" + pptx.Length);

        Deck back;
        using (var ms = new MemoryStream(pptx)) back = PptxIO.Load(ms);
        var page = back.Current;
        int images = 0;
        foreach (var el in page.Elements) if (el.Kind == ShKind.Image) images++;
        Check("slide count", back.Pages.Count, 1);
        Check("image count", images, 1);
        foreach (var el in page.Elements)
        {
            if (el.Kind != ShKind.Image) continue;
            Check("image ext", el.ImageExt, "png");
            Check("image name", el.ImageName, "测试图片");
            Check("image x", (int)el.X, 300);
            Check("image w", (int)el.W, 640);
            Check("image bytes", el.ImageData == null ? 0 : el.ImageData.Length, png.Length);
        }
        Console.WriteLine("FAILCOUNT=" + fail);
        return fail == 0 ? 0 : 1;
    }
}

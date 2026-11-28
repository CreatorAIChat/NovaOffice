using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Packaging;
using NovaOffice.Slide;

internal static class M16Probe
{
    private static int _fail;
    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " :: " + detail);
        if (!ok) _fail++;
    }

    private static string ReadPart(Package pkg, string uri)
    {
        var part = pkg.GetPart(new Uri(uri, UriKind.Relative));
        using (var s = part.GetStream(FileMode.Open, FileAccess.Read))
        using (var r = new StreamReader(s, System.Text.Encoding.UTF8))
            return r.ReadToEnd();
    }

    private static void Main()
    {
        string dir = "E:\\NovaOffice\\docs\\m16-probe";
        Directory.CreateDirectory(dir);
        var deck = Deck.CreateEmpty();
        var page = deck.Current;
        page.Elements.Clear();
        page.Elements.Add(new ShEle
        {
            Kind = ShKind.Text, X = 80, Y = 60, W = 800, H = 70,
            Text = "NOVA 图表与动画", FontSize = 40, Bold = true, Color = Color.FromArgb(18, 20, 24)
        });
        var chart = new ShEle
        {
            Kind = ShKind.Chart, X = 160, Y = 190, W = 820, H = 450,
            ChartKind = PptChartKind.Column, ChartTitle = "季度销售", ChartLegend = true
        };
        chart.ChartCats.AddRange(new[] { "第一季度", "第二季度", "第三季度", "第四季度" });
        chart.ChartVals.AddRange(new[] { 128.0, 156.0, 142.0, 188.0 });
        page.Elements.Add(chart);

        page.Animations.Add(new SlideAnim { Element = 0, Effect = AnimEffect.Fade, DelayMs = 0, DurationMs = 600 });
        page.Animations.Add(new SlideAnim { Element = 1, Effect = AnimEffect.Zoom, DelayMs = 800, DurationMs = 700 });
        string path = Path.Combine(dir, "m16-ppt.pptx");
        PptxIO.Save(deck, path);
        string slideXml = null;
        int embedCount = 0;
        using (var pkg = Package.Open(path, FileMode.Open, FileAccess.Read))
        {
            foreach (var part in pkg.GetParts())
            {
                string u = part.Uri.OriginalString;
                if (u.EndsWith("/ppt/slides/slide1.xml") || u == "ppt/slides/slide1.xml")
                {
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read))
                    using (var r = new StreamReader(s, System.Text.Encoding.UTF8))
                        slideXml = r.ReadToEnd();
                }
                if (u.Contains("/ppt/embeddings/") || u.StartsWith("ppt/embeddings/")) embedCount++;
            }
        }
        Check(slideXml != null && slideXml.Contains("<p:timing") && slideXml.Contains("animEffect") && slideXml.Contains("spTgt"),
            "PPT_NATIVE_TIMING", slideXml == null ? "no slide" : (slideXml.Contains("<p:timing") ? "p:timing + animEffect" : "missing p:timing"));
        Check(embedCount == 1, "PPT_EMBED_XLSX", embedCount + " embedded workbook");

        var back = PptxIO.Load(path);
        Check(back.Pages.Count == 1, "PPT_PAGES", back.Pages.Count.ToString());
        var p1 = back.Pages[0];
        int charts = 0;
        ShEle got = null;
        foreach (var e in p1.Elements) if (e.Kind == ShKind.Chart) { charts++; got = e; }
        Check(charts == 1, "PPT_CHART_COUNT", charts.ToString());
        if (got != null)
        {
            Check(got.ChartKind == PptChartKind.Column && got.ChartTitle == "季度销售" && got.ChartLegend,
                "PPT_CHART_META", got.ChartKind + " " + got.ChartTitle + " legend=" + got.ChartLegend);
            Check(got.ChartCats.Count == 4 && got.ChartVals.Count == 4 && got.ChartVals[3] == 188.0,
                "PPT_CHART_DATA", got.ChartCats.Count + " cat / " + got.ChartVals.Count + " val");
            Check(Math.Abs(got.X - 160) < 1 && Math.Abs(got.Y - 190) < 1 && Math.Abs(got.W - 820) < 1,
                "PPT_CHART_GEOM", got.X + "," + got.Y + " " + got.W + "x" + got.H);
        }
        Check(p1.Animations.Count == 2, "PPT_ANIM_COUNT", p1.Animations.Count.ToString());
        if (p1.Animations.Count == 2)
        {
            Check(p1.Animations[0].Effect == AnimEffect.Fade && p1.Animations[0].Element == 0 &&
                  p1.Animations[1].Effect == AnimEffect.Zoom && p1.Animations[1].DelayMs == 800,
                "PPT_ANIM_DATA", p1.Animations[0].Effect + "@" + p1.Animations[0].DelayMs + " / " +
                                 p1.Animations[1].Effect + "@" + p1.Animations[1].DelayMs);
        }

        var all = Deck.CreateEmpty();
        all.Current.Elements.Clear();
        var kinds = new[] { PptChartKind.Column, PptChartKind.Bar, PptChartKind.Line, PptChartKind.Pie, PptChartKind.Area };
        for (int i = 0; i < kinds.Length; i++)
        {
            var c = new ShEle
            {
                Kind = ShKind.Chart, X = 90, Y = 80 + i * 120, W = 520, H = 100,
                ChartKind = kinds[i], ChartTitle = kinds[i].ToString(), ChartLegend = i % 2 == 0
            };
            c.ChartCats.AddRange(new[] { "A", "B", "C" });
            c.ChartVals.AddRange(new[] { 10.0, 20.0, 15.0 });
            all.Current.Elements.Add(c);
        }
        string path2 = Path.Combine(dir, "m16-ppt-kinds.pptx");
        PptxIO.Save(all, path2);
        var back2 = PptxIO.Load(path2);
        int n = 0;
        foreach (var e in back2.Pages[0].Elements) if (e.Kind == ShKind.Chart) n++;
        Check(n == 5, "PPT_CHART_KINDS", n.ToString());

        PptxIO.Save(back, Path.Combine(dir, "m16-ppt-resave.pptx"));
        var again = PptxIO.Load(Path.Combine(dir, "m16-ppt-resave.pptx"));
        int charts2 = 0;
        foreach (var e in again.Pages[0].Elements) if (e.Kind == ShKind.Chart) charts2++;
        Check(charts2 == 1 && again.Pages[0].Animations.Count == 2, "PPT_RESAVE", charts2 + " chart / " + again.Pages[0].Animations.Count + " anim");

        string native = Path.Combine(dir, "m16-native.nvppt");
        DeckIO.Save(deck, native);
        var nat = DeckIO.Load(native);
        int cn = 0;
        ShEle cnEl = null;
        foreach (var e in nat.Pages[0].Elements) if (e.Kind == ShKind.Chart) { cn++; cnEl = e; }
        Check(cn == 1 && nat.Pages[0].Animations.Count == 2 && cnEl != null && cnEl.ChartVals.Count == 4,
            "NVPPT_NATIVE", cn + " chart / " + nat.Pages[0].Animations.Count + " anim / " + (cnEl == null ? 0 : cnEl.ChartVals.Count) + " val / " + (cnEl == null ? 0 : cnEl.ChartCats.Count) + " cat / " + (cnEl == null ? "" : cnEl.Kind.ToString()));

        Console.WriteLine("M16 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}

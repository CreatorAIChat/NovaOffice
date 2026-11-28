using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using System.Xml;
using NovaOffice.Core;

namespace NovaOffice.Slide
{
    /// <summary>NOVA 原生演示格式（.nvppt），同时用于撤销快照。</summary>
    public static class DeckIO
    {
        public static void Save(Deck deck, string path)
        {
            File.WriteAllBytes(path, ToBytes(deck));
        }

        public static byte[] ToBytes(Deck deck)
        {
            using (var ms = new MemoryStream())
            {
                using (var w = XmlWriter.Create(ms, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false }))
                {
                    w.WriteStartDocument(true);
                    w.WriteStartElement("novaDeck");
                    w.WriteAttributeString("version", "1");
                    w.WriteStartElement("master");
                    w.WriteAttributeString("bg", Theme.Hex(deck.Master.Bg));
                    foreach (var p in deck.Master.Placeholders)
                    {
                        w.WriteStartElement("ph");
                        w.WriteAttributeString("type", p.Type);
                        w.WriteAttributeString("x", p.X.ToString("0.##"));
                        w.WriteAttributeString("y", p.Y.ToString("0.##"));
                        w.WriteAttributeString("w", p.W.ToString("0.##"));
                        w.WriteAttributeString("h", p.H.ToString("0.##"));
                        w.WriteAttributeString("size", p.FontSize.ToString("0.##"));
                        w.WriteAttributeString("bold", p.Bold ? "1" : "0");
                        w.WriteAttributeString("color", Theme.Hex(p.Color));
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                    foreach (var page in deck.Pages)
                    {
                        w.WriteStartElement("slide");
                        w.WriteAttributeString("bg", Theme.Hex(page.Bg));
                        w.WriteAttributeString("transition", page.Transition.ToString());
                        foreach (var e in page.Elements)
                        {
                            w.WriteStartElement("shape");
                            w.WriteAttributeString("kind", e.Kind.ToString());
                            w.WriteAttributeString("x", e.X.ToString("0.##"));
                            w.WriteAttributeString("y", e.Y.ToString("0.##"));
                            w.WriteAttributeString("w", e.W.ToString("0.##"));
                            w.WriteAttributeString("h", e.H.ToString("0.##"));
                            w.WriteAttributeString("size", e.FontSize.ToString("0.##"));
                            w.WriteAttributeString("bold", e.Bold ? "1" : "0");
                            w.WriteAttributeString("italic", e.Italic ? "1" : "0");
                            w.WriteAttributeString("color", Theme.Hex(e.Color));
                            w.WriteAttributeString("fill", e.Fill.A == 0 ? "none" : Theme.Hex(e.Fill));
                            w.WriteAttributeString("line", e.Line.A == 0 ? "none" : Theme.Hex(e.Line));
                            w.WriteAttributeString("align", e.Align.ToString());
                            if (!string.IsNullOrEmpty(e.Placeholder)) w.WriteAttributeString("ph", e.Placeholder);
                            if (e.Kind == ShKind.SmartArt)
                            {
                                w.WriteAttributeString("smartlayout", e.SmartLayout.ToString());
                                w.WriteAttributeString("accent", Theme.Hex(e.SmartAccent));
                                w.WriteStartElement("smartitems");
                                foreach (var it in e.SmartItems) w.WriteElementString("item", it ?? "");
                                w.WriteEndElement();
                            }
                            if (e.Kind == ShKind.Chart)
                            {
                                w.WriteAttributeString("chartkind", e.ChartKind.ToString());
                                w.WriteAttributeString("charttitle", e.ChartTitle ?? "");
                                w.WriteAttributeString("chartseries", e.ChartSeriesName ?? "");
                                w.WriteAttributeString("legend", e.ChartLegend ? "1" : "0");
                                w.WriteStartElement("categories");
                                foreach (var c in e.ChartCats) w.WriteElementString("category", c);
                                w.WriteEndElement();
                                w.WriteStartElement("values");
                                foreach (var v in e.ChartVals) w.WriteElementString("value", v.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
                                w.WriteEndElement();
                            }
                            if (e.ImageData != null && e.ImageData.Length > 0)
                            {
                                w.WriteAttributeString("ext", e.ImageExt ?? "png");
                                w.WriteAttributeString("image", Convert.ToBase64String(e.ImageData));
                                w.WriteAttributeString("imgname", e.ImageName ?? "图片");
                                if (e.CropLeft > 0f) w.WriteAttributeString("cropl", e.CropLeft.ToString("0.#####"));
                                if (e.CropTop > 0f) w.WriteAttributeString("cropt", e.CropTop.ToString("0.#####"));
                                if (e.CropRight > 0f) w.WriteAttributeString("cropr", e.CropRight.ToString("0.#####"));
                                if (e.CropBottom > 0f) w.WriteAttributeString("cropb", e.CropBottom.ToString("0.#####"));
                                if (e.FlipH) w.WriteAttributeString("fliph", "1");
                                if (e.FlipV) w.WriteAttributeString("flipv", "1");
                                if (e.Brightness != 0) w.WriteAttributeString("bright", e.Brightness.ToString());
                                if (e.Contrast != 0) w.WriteAttributeString("contrast", e.Contrast.ToString());
                                if (e.Transparency != 0) w.WriteAttributeString("trans", e.Transparency.ToString());
                                if (e.Grayscale) w.WriteAttributeString("gray", "1");
                                if (e.BorderWidth > 0) w.WriteAttributeString("borderw", e.BorderWidth.ToString());
                                if (e.BorderWidth > 0) w.WriteAttributeString("bordercolor", Theme.Hex(e.BorderColor));
                                if (e.Shadow) w.WriteAttributeString("shadow", "1");
                            }
                            if (e.Kind == ShKind.Table)
                            {
                                e.EnsureTable();
                                w.WriteAttributeString("tablerows", e.TableRows.ToString());
                                w.WriteAttributeString("tablecols", e.TableCols.ToString());
                                w.WriteAttributeString("tableheader", Theme.Hex(e.TableHeaderFill));
                                w.WriteStartElement("colwidths");
                                foreach (float f in e.TableColWidths) w.WriteElementString("width", f.ToString("0.##"));
                                w.WriteEndElement();
                                w.WriteStartElement("rowheights");
                                foreach (float f in e.TableRowHeights) w.WriteElementString("height", f.ToString("0.##"));
                                w.WriteEndElement();
                                w.WriteStartElement("tablecells");
                                for (int i = 0; i < e.TableCells.Count; i++)
                                    w.WriteElementString("cell", e.TableCells[i] ?? "");
                                w.WriteEndElement();
                            }
                            if (e.Kind != ShKind.Chart && e.Kind != ShKind.SmartArt && e.Kind != ShKind.Table) w.WriteString(e.Text ?? "");
                            w.WriteEndElement();
                        }
                        if (page.Animations.Count > 0)
                        {
                            w.WriteStartElement("animations");
                            foreach (var a in page.Animations)
                            {
                                w.WriteStartElement("anim");
                                w.WriteAttributeString("element", a.Element.ToString());
                                w.WriteAttributeString("effect", a.Effect.ToString());
                                w.WriteAttributeString("delay", a.DelayMs.ToString());
                                w.WriteAttributeString("duration", a.DurationMs.ToString());
                                w.WriteEndElement();
                            }
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                    w.WriteEndDocument();
                }
                return ms.ToArray();
            }
        }

        public static Deck FromBytes(byte[] bytes)
        {
            using (var ms = new MemoryStream(bytes))
                return Load(ms);
        }

        public static Deck Load(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                return Load(fs);
        }

        public static Deck Load(Stream stream)
        {
            var deck = new Deck();
            var doc = new XmlDocument();
            doc.Load(stream);

            var masterEl = doc.DocumentElement["master"];
            if (masterEl != null)
            {
                var master = new SlideMaster { Bg = Theme.FromHex(masterEl.GetAttribute("bg"), Color.White) };
                foreach (XmlNode mn in masterEl.ChildNodes)
                {
                    if (!(mn is XmlElement) || mn.LocalName != "ph") continue;
                    var me = (XmlElement)mn;
                    master.Placeholders.Add(new MasterPlaceholder
                    {
                        Type = me.GetAttribute("type"),
                        X = ParseF(me.GetAttribute("x"), 96),
                        Y = ParseF(me.GetAttribute("y"), 210),
                        W = ParseF(me.GetAttribute("w"), 1088),
                        H = ParseF(me.GetAttribute("h"), 130),
                        FontSize = ParseF(me.GetAttribute("size"), 54),
                        Bold = me.GetAttribute("bold") == "1",
                        Color = Theme.FromHex(me.GetAttribute("color"), Color.Black)
                    });
                }
                deck.Master = master;
            }

            foreach (XmlNode sn in doc.DocumentElement.ChildNodes)
            {
                if (!(sn is XmlElement) || sn.LocalName != "slide") continue;
                var el = (XmlElement)sn;
                var page = new SlidePage { Bg = Theme.FromHex(el.GetAttribute("bg"), Color.White) };
                try { page.Transition = (SlideTransition)Enum.Parse(typeof(SlideTransition), el.GetAttribute("transition")); }
                catch { page.Transition = SlideTransition.None; }
                foreach (XmlNode en in el.ChildNodes)
                {
                    if (!(en is XmlElement)) continue;
                    var child = (XmlElement)en;
                    if (child.LocalName == "animations")
                    {
                        foreach (XmlNode an in child.ChildNodes)
                        {
                            if (!(an is XmlElement) || an.LocalName != "anim") continue;
                            var ae = (XmlElement)an;
                            var a = new SlideAnim();
                            int.TryParse(ae.GetAttribute("element"), out a.Element);
                            int.TryParse(ae.GetAttribute("delay"), out a.DelayMs);
                            int.TryParse(ae.GetAttribute("duration"), out a.DurationMs);
                            if (a.DurationMs <= 0) a.DurationMs = 600;
                            try { a.Effect = (AnimEffect)Enum.Parse(typeof(AnimEffect), ae.GetAttribute("effect")); }
                            catch { a.Effect = AnimEffect.Fade; }
                            page.Animations.Add(a);
                        }
                        continue;
                    }
                    if (child.LocalName != "shape") continue;
                    var se = child;
                    var shape = new ShEle();
                    try { shape.Kind = (ShKind)Enum.Parse(typeof(ShKind), se.GetAttribute("kind")); } catch { shape.Kind = ShKind.Text; }
                    shape.X = ParseF(se.GetAttribute("x"), 80);
                    shape.Y = ParseF(se.GetAttribute("y"), 60);
                    shape.W = ParseF(se.GetAttribute("w"), 300);
                    shape.H = ParseF(se.GetAttribute("h"), 80);
                    shape.FontSize = ParseF(se.GetAttribute("size"), 32);
                    shape.Bold = se.GetAttribute("bold") == "1";
                    shape.Italic = se.GetAttribute("italic") == "1";
                    shape.Color = Theme.FromHex(se.GetAttribute("color"), Color.Black);
                    string fill = se.GetAttribute("fill");
                    shape.Fill = fill == "none" || string.IsNullOrEmpty(fill) ? Color.Transparent : Theme.FromHex(fill, Color.Transparent);
                    string line = se.GetAttribute("line");
                    shape.Line = line == "none" || string.IsNullOrEmpty(line) ? Color.Transparent : Theme.FromHex(line, Color.Transparent);
                    try { shape.Align = (ShAlign)Enum.Parse(typeof(ShAlign), se.GetAttribute("align")); } catch { shape.Align = ShAlign.Left; }
                    shape.Placeholder = se.GetAttribute("ph");
                    if (shape.Kind == ShKind.SmartArt)
                    {
                        try { shape.SmartLayout = (SmartLayoutKind)Enum.Parse(typeof(SmartLayoutKind), se.GetAttribute("smartlayout")); }
                        catch { shape.SmartLayout = SmartLayoutKind.List; }
                        shape.SmartAccent = Theme.FromHex(se.GetAttribute("accent"), Color.FromArgb(0, 208, 156));
                        foreach (XmlNode cn in se.ChildNodes)
                        {
                            if (!(cn is XmlElement) || cn.LocalName != "smartitems") continue;
                            foreach (XmlNode it in cn.ChildNodes)
                                if (it is XmlElement && it.LocalName == "item") shape.SmartItems.Add(it.InnerText);
                        }
                    }
                    if (shape.Kind == ShKind.Chart)
                    {
                        try { shape.ChartKind = (PptChartKind)Enum.Parse(typeof(PptChartKind), se.GetAttribute("chartkind")); }
                        catch { shape.ChartKind = PptChartKind.Column; }
                        shape.ChartTitle = se.GetAttribute("charttitle");
                        shape.ChartSeriesName = se.GetAttribute("chartseries");
                        shape.ChartLegend = se.GetAttribute("legend") == "1";
                        foreach (XmlNode cn in se.ChildNodes)
                        {
                            if (!(cn is XmlElement)) continue;
                            if (cn.LocalName == "categories")
                            {
                                foreach (XmlNode cat in cn.ChildNodes)
                                    if (cat is XmlElement && cat.LocalName == "category") shape.ChartCats.Add(cat.InnerText);
                            }
                            else if (cn.LocalName == "values")
                            {
                                foreach (XmlNode val in cn.ChildNodes)
                                    if (val is XmlElement && val.LocalName == "value")
                                    {
                                        double d = 0;
                                        double.TryParse(val.InnerText, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out d);
                                        shape.ChartVals.Add(d);
                                    }
                            }
                        }
                    }
                    if (shape.Kind == ShKind.Table)
                    {
                        int.TryParse(se.GetAttribute("tablerows"), out shape.TableRows);
                        int.TryParse(se.GetAttribute("tablecols"), out shape.TableCols);
                        if (shape.TableRows < 1) shape.TableRows = 3;
                        if (shape.TableCols < 1) shape.TableCols = 3;
                        shape.TableHeaderFill = Theme.FromHex(se.GetAttribute("tableheader"), Color.FromArgb(238, 243, 248));
                        foreach (XmlNode cn in se.ChildNodes)
                        {
                            if (!(cn is XmlElement)) continue;
                            if (cn.LocalName == "colwidths")
                            {
                                foreach (XmlNode wn in cn.ChildNodes)
                                    if (wn is XmlElement) shape.TableColWidths.Add(ParseF(wn.InnerText, shape.W / shape.TableCols));
                            }
                            else if (cn.LocalName == "rowheights")
                            {
                                foreach (XmlNode hn in cn.ChildNodes)
                                    if (hn is XmlElement) shape.TableRowHeights.Add(ParseF(hn.InnerText, shape.H / shape.TableRows));
                            }
                            else if (cn.LocalName == "tablecells")
                            {
                                foreach (XmlNode cel in se.GetElementsByTagName("cell"))
                                    if (cel is XmlElement) shape.TableCells.Add(cel.InnerText);
                            }
                        }
                        shape.EnsureTable();
                    }
                    else if (shape.Kind != ShKind.SmartArt) shape.Text = se.InnerText;
                    string image = se.GetAttribute("image");
                    if (!string.IsNullOrEmpty(image))
                    {
                        try { shape.ImageData = Convert.FromBase64String(image); } catch { shape.ImageData = null; }
                        shape.ImageExt = string.IsNullOrEmpty(se.GetAttribute("ext")) ? "png" : se.GetAttribute("ext");
                        shape.ImageName = string.IsNullOrEmpty(se.GetAttribute("imgname")) ? "图片" : se.GetAttribute("imgname");
                        shape.CropLeft = Math.Max(0f, Math.Min(0.48f, ParseF(se.GetAttribute("cropl"), 0f)));
                        shape.CropTop = Math.Max(0f, Math.Min(0.48f, ParseF(se.GetAttribute("cropt"), 0f)));
                        shape.CropRight = Math.Max(0f, Math.Min(0.48f, ParseF(se.GetAttribute("cropr"), 0f)));
                        shape.CropBottom = Math.Max(0f, Math.Min(0.48f, ParseF(se.GetAttribute("cropb"), 0f)));
                        shape.FlipH = se.GetAttribute("fliph") == "1";
                        shape.FlipV = se.GetAttribute("flipv") == "1";
                        int ib, ic, it, ibw;
                        if (int.TryParse(se.GetAttribute("bright"), out ib)) shape.Brightness = Math.Max(-100, Math.Min(100, ib));
                        if (int.TryParse(se.GetAttribute("contrast"), out ic)) shape.Contrast = Math.Max(-100, Math.Min(100, ic));
                        if (int.TryParse(se.GetAttribute("trans"), out it)) shape.Transparency = Math.Max(0, Math.Min(100, it));
                        shape.Grayscale = se.GetAttribute("gray") == "1";
                        if (int.TryParse(se.GetAttribute("borderw"), out ibw)) shape.BorderWidth = Math.Max(0, Math.Min(12, ibw));
                        shape.BorderColor = Theme.FromHex(se.GetAttribute("bordercolor"), Color.White);
                        shape.Shadow = se.GetAttribute("shadow") == "1";
                    }
                    page.Elements.Add(shape);
                }
                deck.Pages.Add(page);
            }

            if (deck.Pages.Count == 0) deck.Pages.Add(new SlidePage());
            deck.Active = 0;
            return deck;
        }

        private static float ParseF(string s, float fallback)
        {
            float f;
            return float.TryParse(s, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out f) ? f : fallback;
        }
    }
}



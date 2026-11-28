using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Text;
using System.Xml;
using NovaOffice.Core;
using NovaOffice.Sheet;

namespace NovaOffice.Slide
{
    /// <summary>最小合规 PresentationML 打包与解析（PPTX）。</summary>
    public static class PptxIO
    {
        private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
        private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string OfficeDocRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
        private const string SlideRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
        private const string MasterRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
        private const string LayoutRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
        private const string ThemeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
        private const string ImageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
        private const string NotesSlideRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
        private const string NotesMasterRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";
        private const string ChartRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
        private const string PackageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
        private const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        private const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        private const string PresType = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
        private const string SlideType = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
        private const string MasterType = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml";
        private const string LayoutType = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml";
        private const string ThemeType = "application/vnd.openxmlformats-officedocument.theme+xml";
        private const string NotesSlideType = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
        private const string NotesMasterType = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
        private const string ChartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
        private const string EmbedXlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

        private const int EmuPerUnit = 9525;

        public static void Save(Deck deck, string path)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                Save(deck, fs);
        }

        public static byte[] ToBytes(Deck deck)
        {
            using (var ms = new MemoryStream())
            {
                Save(deck, ms);
                return ms.ToArray();
            }
        }

        public static void Save(Deck deck, Stream stream)
        {
            using (var pkg = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
            {
                try { pkg.PackageProperties.Creator = "NOVA Office"; } catch { }

                var presPart = pkg.CreatePart(new Uri("/ppt/presentation.xml", UriKind.Relative), PresType);
                pkg.CreateRelationship(new Uri("ppt/presentation.xml", UriKind.Relative), TargetMode.Internal, OfficeDocRel);

                var masterPart = pkg.CreatePart(new Uri("/ppt/slideMasters/slideMaster1.xml", UriKind.Relative), MasterType);
                var layoutPart = pkg.CreatePart(new Uri("/ppt/slideLayouts/slideLayout1.xml", UriKind.Relative), LayoutType);
                var themePart = pkg.CreatePart(new Uri("/ppt/theme/theme1.xml", UriKind.Relative), ThemeType);

                var masterRel = presPart.CreateRelationship(new Uri("slideMasters/slideMaster1.xml", UriKind.Relative), TargetMode.Internal, MasterRel);
                presPart.CreateRelationship(new Uri("theme/theme1.xml", UriKind.Relative), TargetMode.Internal, ThemeRel);
                var masterLayoutRel = masterPart.CreateRelationship(new Uri("../slideLayouts/slideLayout1.xml", UriKind.Relative), TargetMode.Internal, LayoutRel);
                masterPart.CreateRelationship(new Uri("../theme/theme1.xml", UriKind.Relative), TargetMode.Internal, ThemeRel);
                layoutPart.CreateRelationship(new Uri("../slideMasters/slideMaster1.xml", UriKind.Relative), TargetMode.Internal, MasterRel);

                var slideParts = new List<PackagePart>();
                var slideRelIds = new List<string>();
                var imageRelMaps = new List<Dictionary<int, string>>();
                var chartRelMaps = new List<Dictionary<int, string>>();
                var notesSlides = new List<string>();
                int chartNo = 1;
                string notesMasterRelId = null;
                PackagePart notesMasterPart = null;
                bool hasNotes = false;
                for (int i = 0; i < deck.Pages.Count; i++)
                    if (!string.IsNullOrWhiteSpace(deck.Pages[i].Notes)) { hasNotes = true; break; }
                if (hasNotes)
                {
                    notesMasterPart = pkg.CreatePart(new Uri("/ppt/notesMasters/notesMaster1.xml", UriKind.Relative), NotesMasterType);
                    notesMasterPart.CreateRelationship(new Uri("../theme/theme1.xml", UriKind.Relative), TargetMode.Internal, ThemeRel);
                    notesMasterRelId = presPart.CreateRelationship(new Uri("notesMasters/notesMaster1.xml", UriKind.Relative), TargetMode.Internal, NotesMasterRel).Id;
                }
                int mediaIndex = 1;
                for (int i = 0; i < deck.Pages.Count; i++)
                {
                    var part = pkg.CreatePart(new Uri("/ppt/slides/slide" + (i + 1) + ".xml", UriKind.Relative), SlideType);
                    part.CreateRelationship(new Uri("../slideLayouts/slideLayout1.xml", UriKind.Relative), TargetMode.Internal, LayoutRel);
                    var rel = presPart.CreateRelationship(new Uri("slides/slide" + (i + 1) + ".xml", UriKind.Relative), TargetMode.Internal, SlideRel);
                    slideRelIds.Add(rel.Id);

                    var map = new Dictionary<int, string>();
                    var chartMap = new Dictionary<int, string>();
                    for (int ei = 0; ei < deck.Pages[i].Elements.Count; ei++)
                    {
                        var e = deck.Pages[i].Elements[ei];
                        if (e.Kind == ShKind.Chart)
                        {
                            int no = chartNo++;
                            var chartPart = pkg.CreatePart(new Uri("/ppt/charts/chart" + no + ".xml", UriKind.Relative), ChartType);
                            var embedPart = pkg.CreatePart(new Uri("/ppt/embeddings/Microsoft_Excel_Sheet" + no + ".xlsx", UriKind.Relative), EmbedXlsxType);
                            using (var ms = embedPart.GetStream(FileMode.Create, FileAccess.Write))
                            {
                                var bytes = BuildChartWorkbook(e);
                                ms.Write(bytes, 0, bytes.Length);
                            }
                            var embedRel = chartPart.CreateRelationship(new Uri("../embeddings/Microsoft_Excel_Sheet" + no + ".xlsx", UriKind.Relative),
                                TargetMode.Internal, PackageRel);
                            chartMap[ei] = part.CreateRelationship(new Uri("../charts/chart" + no + ".xml", UriKind.Relative),
                                TargetMode.Internal, ChartRel).Id;
                            WritePptChartPart(chartPart, e, embedRel.Id);
                            continue;
                        }
                        if (e.Kind != ShKind.Image || e.ImageData == null || e.ImageData.Length == 0) continue;
                        string ext = NormalizeImageExt(e.ImageExt);
                        string mediaName = "image" + mediaIndex++ + "." + ext;
                        var mediaPart = pkg.CreatePart(new Uri("/ppt/media/" + mediaName, UriKind.Relative), ImageContentType(ext));
                        using (var ms = mediaPart.GetStream(FileMode.Create, FileAccess.Write))
                            ms.Write(e.ImageData, 0, e.ImageData.Length);
                        var ir = part.CreateRelationship(new Uri("../media/" + mediaName, UriKind.Relative), TargetMode.Internal, ImageRel);
                        map[ei] = ir.Id;
                    }
                    imageRelMaps.Add(map);
                    chartRelMaps.Add(chartMap);
                    slideParts.Add(part);

                    if (!string.IsNullOrWhiteSpace(deck.Pages[i].Notes))
                    {
                        var np = pkg.CreatePart(new Uri("/ppt/notesSlides/notesSlide" + (i + 1) + ".xml", UriKind.Relative), NotesSlideType);
                        np.CreateRelationship(new Uri("../notesMasters/notesMaster1.xml", UriKind.Relative), TargetMode.Internal, NotesMasterRel);
                        part.CreateRelationship(new Uri("../notesSlides/notesSlide" + (i + 1) + ".xml", UriKind.Relative), TargetMode.Internal, NotesSlideRel);
                        WriteNotesSlide(np, deck.Pages[i].Notes);
                    }
                }

                WritePresentation(presPart, deck.Pages.Count, masterRel.Id, slideRelIds, notesMasterRelId);
                WriteMaster(masterPart, masterLayoutRel.Id, deck.Master);
                WriteLayout(layoutPart, deck.Master);
                WriteTheme(themePart);
                if (notesMasterPart != null) WriteNotesMaster(notesMasterPart);
                for (int i = 0; i < slideParts.Count; i++)
                    WriteSlide(slideParts[i], deck.Pages[i], i + 1, imageRelMaps[i], chartRelMaps[i]);
            }
        }

        private static void WriteClrMap(XmlWriter w)
        {
            w.WriteStartElement("p", "clrMap", P);
            w.WriteAttributeString("bg1", "lt1");
            w.WriteAttributeString("tx1", "dk1");
            w.WriteAttributeString("bg2", "lt2");
            w.WriteAttributeString("tx2", "dk2");
            w.WriteAttributeString("accent1", "accent1");
            w.WriteAttributeString("accent2", "accent2");
            w.WriteAttributeString("accent3", "accent3");
            w.WriteAttributeString("accent4", "accent4");
            w.WriteAttributeString("accent5", "accent5");
            w.WriteAttributeString("accent6", "accent6");
            w.WriteAttributeString("hlink", "hlink");
            w.WriteAttributeString("folHlink", "folHlink");
            w.WriteEndElement();
        }

        private static void WriteNotesMaster(PackagePart part)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("p", "notesMaster", P);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);
                w.WriteStartElement("p", "cSld", P);
                WriteSpTreeStart(w, "Notes Master");
                WriteSpTreeEnd(w);
                w.WriteEndElement();
                WriteClrMap(w);
                w.WriteStartElement("p", "notesStyle", P);
                w.WriteStartElement("a", "lvl1pPr", A);
                w.WriteAttributeString("algn", "l");
                w.WriteStartElement("a", "defRPr", A);
                w.WriteAttributeString("sz", "1200");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteNotesSlide(PackagePart part, string text)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("p", "notes", P);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);
                w.WriteStartElement("p", "cSld", P);
                WriteSpTreeStart(w, "Notes");
                var box = new ShEle
                {
                    Kind = ShKind.Text, X = 120, Y = 100, W = 1040, H = 500,
                    Text = text ?? "", FontSize = 16, Color = Color.FromArgb(24, 26, 30)
                };
                WriteShape(w, box, 2);
                WriteSpTreeEnd(w);
                w.WriteEndElement();
                w.WriteStartElement("p", "clrMapOvr", P);
                w.WriteStartElement("a", "masterClrMapping", A);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WritePresentation(PackagePart part, int slideCount, string masterRelId, List<string> slideRelIds, string notesMasterRelId = null)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("p", "presentation", P);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);

                w.WriteStartElement("p", "sldMasterIdLst", P);
                w.WriteStartElement("p", "sldMasterId", P);
                w.WriteAttributeString("id", "2147483648");
                w.WriteAttributeString("r", "id", R, masterRelId);
                w.WriteEndElement();
                w.WriteEndElement();

                if (notesMasterRelId != null)
                {
                    w.WriteStartElement("p", "notesMasterIdLst", P);
                    w.WriteStartElement("p", "notesMasterId", P);
                    w.WriteAttributeString("r", "id", R, notesMasterRelId);
                    w.WriteEndElement();
                    w.WriteEndElement();
                }

                w.WriteStartElement("p", "sldIdLst", P);
                for (int i = 0; i < slideCount; i++)
                {
                    w.WriteStartElement("p", "sldId", P);
                    w.WriteAttributeString("id", (256 + i).ToString());
                    w.WriteAttributeString("r", "id", R, i < slideRelIds.Count ? slideRelIds[i] : "rId" + (i + 2));
                    w.WriteEndElement();
                }
                w.WriteEndElement();

                w.WriteStartElement("p", "sldSz", P);
                w.WriteAttributeString("cx", "12192000");
                w.WriteAttributeString("cy", "6858000");
                w.WriteEndElement();

                w.WriteStartElement("p", "notesSz", P);
                w.WriteAttributeString("cx", "6858000");
                w.WriteAttributeString("cy", "9144000");
                w.WriteEndElement();

                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteMaster(PackagePart part, string layoutRelId, SlideMaster master)
        {
            if (master == null) master = SlideMaster.CreateDefault();
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("p", "sldMaster", P);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);

                w.WriteStartElement("p", "cSld", P);
                WriteBg(w, master.Bg);
                WriteSpTreeStart(w, "Master");
                int id = 2;
                foreach (var mp in master.Placeholders)
                    WritePlaceholderShape(w, mp, id++, true);
                WriteSpTreeEnd(w);
                w.WriteEndElement();

                w.WriteStartElement("p", "clrMap", P);
                w.WriteAttributeString("bg1", "lt1");
                w.WriteAttributeString("tx1", "dk1");
                w.WriteAttributeString("bg2", "lt2");
                w.WriteAttributeString("tx2", "dk2");
                w.WriteAttributeString("accent1", "accent1");
                w.WriteAttributeString("accent2", "accent2");
                w.WriteAttributeString("accent3", "accent3");
                w.WriteAttributeString("accent4", "accent4");
                w.WriteAttributeString("accent5", "accent5");
                w.WriteAttributeString("accent6", "accent6");
                w.WriteAttributeString("hlink", "hlink");
                w.WriteAttributeString("folHlink", "folHlink");
                w.WriteEndElement();

                w.WriteStartElement("p", "sldLayoutIdLst", P);
                w.WriteStartElement("p", "sldLayoutId", P);
                w.WriteAttributeString("id", "2147483649");
                w.WriteAttributeString("r", "id", R, layoutRelId);
                w.WriteEndElement();
                w.WriteEndElement();

                w.WriteStartElement("p", "txStyles", P);
                WriteTextStyle(w, "titleStyle", 4400, true);
                WriteTextStyle(w, "bodyStyle", 2400, false);
                WriteTextStyle(w, "otherStyle", 1800, false);
                w.WriteEndElement();

                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteLayout(PackagePart part, SlideMaster master)
        {
            if (master == null) master = SlideMaster.CreateDefault();
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("p", "sldLayout", P);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);
                w.WriteAttributeString("type", "blank");
                w.WriteAttributeString("preserve", "1");

                w.WriteStartElement("p", "cSld", P);
                w.WriteAttributeString("name", "NOVA 母版版式");
                WriteSpTreeStart(w, "Layout");
                int id = 2;
                foreach (var mp in master.Placeholders)
                    WritePlaceholderShape(w, mp, id++, false);
                WriteSpTreeEnd(w);
                w.WriteEndElement();

                w.WriteStartElement("p", "clrMapOvr", P);
                w.WriteStartElement("a", "masterClrMapping", A);
                w.WriteEndElement();
                w.WriteEndElement();

                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static string PhType(string type)
        {
            if (string.Equals(type, "footer", StringComparison.OrdinalIgnoreCase)) return "ftr";
            if (string.Equals(type, "slideNumber", StringComparison.OrdinalIgnoreCase)) return "sldNum";
            if (string.Equals(type, "body", StringComparison.OrdinalIgnoreCase)) return "body";
            return "title";
        }

        private static void WritePlaceholderShape(XmlWriter w, MasterPlaceholder mp, int id, bool inMaster)
        {
            w.WriteStartElement("p", "sp", P);
            w.WriteStartElement("p", "nvSpPr", P);
            w.WriteStartElement("p", "cNvPr", P);
            w.WriteAttributeString("id", id.ToString());
            w.WriteAttributeString("name", (inMaster ? "母版" : "占位符") + mp.Type);
            w.WriteEndElement();
            w.WriteStartElement("p", "cNvSpPr", P);
            w.WriteStartElement("a", "spLocks", A);
            w.WriteAttributeString("noGrp", "1");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            w.WriteStartElement("p", "ph", P);
            w.WriteAttributeString("type", PhType(mp.Type));
            w.WriteAttributeString("idx", (mp.Type == "body" ? "1" : mp.Type == "footer" ? "2" : mp.Type == "slideNumber" ? "3" : "0"));
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "spPr", P);
            w.WriteStartElement("a", "xfrm", A);
            w.WriteStartElement("a", "off", A);
            w.WriteAttributeString("x", Emu(mp.X).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("y", Emu(mp.Y).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", A);
            w.WriteAttributeString("cx", Emu(mp.W).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("cy", Emu(mp.H).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "prstGeom", A);
            w.WriteAttributeString("prst", "rect");
            w.WriteStartElement("a", "avLst", A);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "txBody", P);
            w.WriteStartElement("a", "bodyPr", A);
            w.WriteAttributeString("wrap", "square");
            w.WriteAttributeString("rtlCol", "0");
            w.WriteEndElement();
            w.WriteStartElement("a", "lstStyle", A);
            w.WriteEndElement();
            w.WriteStartElement("a", "p", A);
            w.WriteStartElement("a", "endParaRPr", A);
            w.WriteAttributeString("lang", "zh-CN");
            w.WriteAttributeString("sz", Math.Round(mp.FontSize * 100).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteTextStyle(XmlWriter w, string tag, int size, bool bold)
        {
            w.WriteStartElement("p", tag, P);
            w.WriteStartElement("a", "lvl1pPr", A);
            w.WriteStartElement("a", "defRPr", A);
            w.WriteAttributeString("sz", size.ToString(CultureInfo.InvariantCulture));
            if (bold) w.WriteAttributeString("b", "1");
            w.WriteStartElement("a", "latin", A);
            w.WriteAttributeString("typeface", "+mn-lt");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteSpTreeStart(XmlWriter w, string tag)
        {
            w.WriteStartElement("p", "spTree", P);
            w.WriteStartElement("p", "nvGrpSpPr", P);
            w.WriteStartElement("p", "cNvPr", P);
            w.WriteAttributeString("id", "1");
            w.WriteAttributeString("name", tag);
            w.WriteEndElement();
            w.WriteStartElement("p", "cNvGrpSpPr", P);
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "grpSpPr", P);
            w.WriteStartElement("a", "xfrm", A);
            w.WriteStartElement("a", "off", A);
            w.WriteAttributeString("x", "0"); w.WriteAttributeString("y", "0");
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", A);
            w.WriteAttributeString("cx", "0"); w.WriteAttributeString("cy", "0");
            w.WriteEndElement();
            w.WriteStartElement("a", "chOff", A);
            w.WriteAttributeString("x", "0"); w.WriteAttributeString("y", "0");
            w.WriteEndElement();
            w.WriteStartElement("a", "chExt", A);
            w.WriteAttributeString("cx", "0"); w.WriteAttributeString("cy", "0");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteSpTreeEnd(XmlWriter w)
        {
            w.WriteEndElement();
        }

        private static void WriteBg(XmlWriter w, Color color)
        {
            w.WriteStartElement("p", "bg", P);
            w.WriteStartElement("p", "bgPr", P);
            w.WriteStartElement("a", "solidFill", A);
            w.WriteStartElement("a", "srgbClr", A);
            w.WriteAttributeString("val", Theme.Hex(color));
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "effectLst", A);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteTheme(PackagePart part)
        {
            string xml = @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<a:theme xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" name=""Nova"">
  <a:themeElements>
    <a:clrScheme name=""Nova"">
      <a:dk1><a:srgbClr val=""000000""/></a:dk1>
      <a:lt1><a:srgbClr val=""FFFFFF""/></a:lt1>
      <a:dk2><a:srgbClr val=""121418""/></a:dk2>
      <a:lt2><a:srgbClr val=""F4F5F7""/></a:lt2>
      <a:accent1><a:srgbClr val=""00D09C""/></a:accent1>
      <a:accent2><a:srgbClr val=""4A86FF""/></a:accent2>
      <a:accent3><a:srgbClr val=""FFBA42""/></a:accent3>
      <a:accent4><a:srgbClr val=""E24A50""/></a:accent4>
      <a:accent5><a:srgbClr val=""8A8F98""/></a:accent5>
      <a:accent6><a:srgbClr val=""7A5CD6""/></a:accent6>
      <a:hlink><a:srgbClr val=""4A86FF""/></a:hlink>
      <a:folHlink><a:srgbClr val=""8A8F98""/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name=""Nova"">
      <a:majorFont><a:latin typeface=""Microsoft YaHei""/><a:ea typeface=""Microsoft YaHei""/><a:cs typeface=""""/></a:majorFont>
      <a:minorFont><a:latin typeface=""Microsoft YaHei""/><a:ea typeface=""Microsoft YaHei""/><a:cs typeface=""""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name=""Nova"">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""><a:tint val=""50000""/></a:schemeClr></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""><a:shade val=""80000""/></a:schemeClr></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w=""6350"" cap=""flat"" cmpd=""sng"" algn=""ctr""><a:solidFill><a:schemeClr val=""phClr""/></a:solidFill><a:prstDash val=""solid""/></a:ln>
        <a:ln w=""12700"" cap=""flat"" cmpd=""sng"" algn=""ctr""><a:solidFill><a:schemeClr val=""phClr""/></a:solidFill><a:prstDash val=""solid""/></a:ln>
        <a:ln w=""19050"" cap=""flat"" cmpd=""sng"" algn=""ctr""><a:solidFill><a:schemeClr val=""phClr""/></a:solidFill><a:prstDash val=""solid""/></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""><a:tint val=""95000""/></a:schemeClr></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""><a:shade val=""90000""/></a:schemeClr></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/>
  <a:extraClrSchemeLst/>
</a:theme>";
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var sw = new StreamWriter(s, new UTF8Encoding(false)))
                sw.Write(xml);
        }

        private static void WriteSlide(PackagePart part, SlidePage page, int index, Dictionary<int, string> imageRels, Dictionary<int, string> chartRels)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("p", "sld", P);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);

                w.WriteStartElement("p", "cSld", P);
                WriteBg(w, page.Bg);
                WriteSpTreeStart(w, "Slide" + index);

                int id = 2;
                var shapeIds = new Dictionary<int, int>();
                for (int i = 0; i < page.Elements.Count; i++)
                {
                    var e = page.Elements[i];
                    int sid = id++;
                    shapeIds[i] = sid;
                    if (e.Kind == ShKind.Image)
                        WritePicture(w, e, sid, imageRels == null ? null : imageRels.ContainsKey(i) ? imageRels[i] : null);
                    else if (e.Kind == ShKind.Chart)
                        WriteGraphicFrame(w, e, sid, chartRels == null ? null : chartRels.ContainsKey(i) ? chartRels[i] : null);
                    else if (e.Kind == ShKind.SmartArt)
                        WriteSmartArtGroup(w, e, sid);
                    else if (e.Kind == ShKind.Table)
                        WriteTableFrame(w, e, sid);
                    else
                        WriteShape(w, e, sid);
                }

                WriteSpTreeEnd(w);
                w.WriteEndElement();

                w.WriteStartElement("p", "clrMapOvr", P);
                w.WriteStartElement("a", "masterClrMapping", A);
                w.WriteEndElement();
                w.WriteEndElement();

                WriteTransition(w, page.Transition);
                WriteNativeTiming(w, page, shapeIds);
                WriteAnimations(w, page);

                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteNativeTiming(XmlWriter w, SlidePage page, Dictionary<int, int> shapeIds)
        {
            if (page.Animations.Count == 0) return;
            int nid = 1;
            w.WriteStartElement("p", "timing", P);
            w.WriteStartElement("p", "tnLst", P);
            w.WriteStartElement("p", "par", P);
            w.WriteStartElement("p", "cTn", P);
            w.WriteAttributeString("id", (nid++).ToString());
            w.WriteAttributeString("dur", "indefinite");
            w.WriteAttributeString("restart", "never");
            w.WriteAttributeString("nodeType", "tmRoot");
            w.WriteStartElement("p", "childTnLst", P);
            w.WriteStartElement("p", "seq", P);
            w.WriteAttributeString("concurrent", "1");
            w.WriteAttributeString("nextAc", "seek");
            w.WriteStartElement("p", "cTn", P);
            w.WriteAttributeString("id", (nid++).ToString());
            w.WriteAttributeString("dur", "indefinite");
            w.WriteAttributeString("nodeType", "mainSeq");
            w.WriteStartElement("p", "childTnLst", P);

            foreach (var a in page.Animations)
            {
                if (!shapeIds.ContainsKey(a.Element)) continue;
                string spid = shapeIds[a.Element].ToString();
                w.WriteStartElement("p", "par", P);
                w.WriteStartElement("p", "cTn", P);
                w.WriteAttributeString("id", (nid++).ToString());
                w.WriteAttributeString("fill", "hold");
                w.WriteStartElement("p", "stCondLst", P);
                w.WriteStartElement("p", "cond", P);
                w.WriteAttributeString("delay", "0");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("p", "childTnLst", P);

                w.WriteStartElement("p", "par", P);
                w.WriteStartElement("p", "cTn", P);
                w.WriteAttributeString("id", (nid++).ToString());
                w.WriteAttributeString("presetID", "10");
                w.WriteAttributeString("presetClass", "entr");
                w.WriteAttributeString("presetSubtype", "0");
                w.WriteAttributeString("fill", "hold");
                w.WriteAttributeString("nodeType", "afterEffect");
                w.WriteStartElement("p", "stCondLst", P);
                w.WriteStartElement("p", "cond", P);
                w.WriteAttributeString("delay", Math.Max(0, a.DelayMs).ToString());
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("p", "childTnLst", P);

                w.WriteStartElement("p", "set", P);
                w.WriteStartElement("p", "cBhvr", P);
                w.WriteStartElement("p", "cTn", P);
                w.WriteAttributeString("id", (nid++).ToString());
                w.WriteAttributeString("dur", "1");
                w.WriteAttributeString("fill", "hold");
                w.WriteStartElement("p", "stCondLst", P);
                w.WriteStartElement("p", "cond", P);
                w.WriteAttributeString("delay", "0");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("p", "tgtEl", P);
                w.WriteStartElement("p", "spTgt", P);
                w.WriteAttributeString("spid", spid);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("p", "attrNameLst", P);
                w.WriteElementString("p", "attrName", P, "style.visibility");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("p", "to", P);
                w.WriteStartElement("p", "strVal", P);
                w.WriteAttributeString("val", "visible");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();

                w.WriteStartElement("p", "animEffect", P);
                w.WriteAttributeString("transition", "in");
                w.WriteAttributeString("filter", "fade");
                w.WriteStartElement("p", "cBhvr", P);
                w.WriteStartElement("p", "cTn", P);
                w.WriteAttributeString("id", (nid++).ToString());
                w.WriteAttributeString("dur", Math.Max(100, a.DurationMs).ToString());
                w.WriteEndElement();
                w.WriteStartElement("p", "tgtEl", P);
                w.WriteStartElement("p", "spTgt", P);
                w.WriteAttributeString("spid", spid);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();

                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
            }

            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteAnimations(XmlWriter w, SlidePage page)
        {
            if (page.Animations.Count == 0) return;
            w.WriteStartElement("p", "extLst", P);
            w.WriteStartElement("p", "ext", P);
            w.WriteAttributeString("uri", "{E1A6B1B2-6D77-4C14-9C7E-NOVAANIM0001}");
            w.WriteStartElement("nva", "timeline", "urn:novaoffice:anim");
            foreach (var a in page.Animations)
            {
                w.WriteStartElement("nva", "anim", "urn:novaoffice:anim");
                w.WriteAttributeString("element", a.Element.ToString());
                w.WriteAttributeString("effect", a.Effect.ToString());
                w.WriteAttributeString("delay", a.DelayMs.ToString());
                w.WriteAttributeString("duration", a.DurationMs.ToString());
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteTableFrame(XmlWriter w, ShEle e, int id)
        {
            e.EnsureTable();
            long cx = (long)Math.Round(e.W * EmuPerUnit);
            long cy = (long)Math.Round(e.H * EmuPerUnit);
            float totalW = 0, totalH = 0;
            foreach (float f in e.TableColWidths) totalW += Math.Max(1, f);
            foreach (float f in e.TableRowHeights) totalH += Math.Max(1, f);
            if (totalW <= 0) totalW = 1;
            if (totalH <= 0) totalH = 1;

            w.WriteStartElement("p", "graphicFrame", P);
            w.WriteStartElement("p", "nvGraphicFramePr", P);
            w.WriteStartElement("p", "cNvPr", P);
            w.WriteAttributeString("id", id.ToString());
            w.WriteAttributeString("name", "表格 " + id);
            w.WriteEndElement();
            w.WriteStartElement("p", "cNvGraphicFramePr", P);
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("p", "xfrm", P);
            w.WriteStartElement("a", "off", A);
            w.WriteAttributeString("x", ((long)Math.Round(e.X * EmuPerUnit)).ToString());
            w.WriteAttributeString("y", ((long)Math.Round(e.Y * EmuPerUnit)).ToString());
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", A);
            w.WriteAttributeString("cx", cx.ToString());
            w.WriteAttributeString("cy", cy.ToString());
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("a", "graphic", A);
            w.WriteStartElement("a", "graphicData", A);
            w.WriteAttributeString("uri", "http://schemas.openxmlformats.org/drawingml/2006/table");
            w.WriteStartElement("a", "tbl", A);
            w.WriteStartElement("a", "tblPr", A);
            w.WriteAttributeString("firstRow", "1");
            w.WriteAttributeString("bandRow", "1");
            w.WriteStartElement("a", "tableStyleId", A);
            w.WriteString("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "tblGrid", A);
            for (int c = 0; c < e.TableCols; c++)
            {
                w.WriteStartElement("a", "gridCol", A);
                w.WriteAttributeString("w", ((long)Math.Round(e.TableColWidths[c] / totalW * cx)).ToString());
                w.WriteEndElement();
            }
            w.WriteEndElement();

            int sz = (int)Math.Round(e.FontSize * 75);
            string border = Theme.Hex(Color.FromArgb(186, 194, 204));
            for (int r = 0; r < e.TableRows; r++)
            {
                w.WriteStartElement("a", "tr", A);
                w.WriteAttributeString("h", ((long)Math.Round(e.TableRowHeights[r] / totalH * cy)).ToString());
                for (int c = 0; c < e.TableCols; c++)
                {
                    w.WriteStartElement("a", "tc", A);
                    w.WriteStartElement("a", "txBody", A);
                    w.WriteStartElement("a", "bodyPr", A); w.WriteEndElement();
                    w.WriteStartElement("a", "lstStyle", A); w.WriteEndElement();
                    string text = e.TableCell(r, c);
                    w.WriteStartElement("a", "p", A);
                    if (text.Length > 0)
                    {
                        w.WriteStartElement("a", "r", A);
                        w.WriteStartElement("a", "rPr", A);
                        w.WriteAttributeString("lang", "zh-CN");
                        w.WriteAttributeString("sz", sz.ToString());
                        if (r == 0) w.WriteAttributeString("b", "1");
                        w.WriteStartElement("a", "solidFill", A);
                        w.WriteStartElement("a", "srgbClr", A);
                        w.WriteAttributeString("val", Theme.Hex(e.Color));
                        w.WriteEndElement();
                        w.WriteEndElement();
                        w.WriteEndElement();
                        w.WriteStartElement("a", "t", A);
                        w.WriteString(text);
                        w.WriteEndElement();
                        w.WriteEndElement();
                    }
                    else
                    {
                        w.WriteStartElement("a", "endParaRPr", A);
                        w.WriteAttributeString("lang", "zh-CN");
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                    w.WriteEndElement();

                    w.WriteStartElement("a", "tcPr", A);
                    WriteTableCellBorder(w, "lnL", border);
                    WriteTableCellBorder(w, "lnR", border);
                    WriteTableCellBorder(w, "lnT", border);
                    WriteTableCellBorder(w, "lnB", border);
                    w.WriteStartElement("a", "solidFill", A);
                    w.WriteStartElement("a", "srgbClr", A);
                    w.WriteAttributeString("val", Theme.Hex(r == 0 ? e.TableHeaderFill : Color.White));
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                }
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteTableCellBorder(XmlWriter w, string name, string color)
        {
            w.WriteStartElement("a", name, A);
            w.WriteAttributeString("w", "6350");
            w.WriteStartElement("a", "solidFill", A);
            w.WriteStartElement("a", "srgbClr", A);
            w.WriteAttributeString("val", color);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteGraphicFrame(XmlWriter w, ShEle e, int id, string relId)
        {
            w.WriteStartElement("p", "graphicFrame", P);
            w.WriteStartElement("p", "nvGraphicFramePr", P);
            w.WriteStartElement("p", "cNvPr", P);
            w.WriteAttributeString("id", id.ToString());
            w.WriteAttributeString("name", (string.IsNullOrEmpty(e.ChartTitle) ? "Chart" : e.ChartTitle) + " " + id);
            w.WriteEndElement();
            w.WriteStartElement("p", "cNvGraphicFramePr", P);
            w.WriteStartElement("a", "graphicFrameLocks", A);
            w.WriteAttributeString("noGrp", "1");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("p", "xfrm", P);
            w.WriteStartElement("a", "off", A);
            w.WriteAttributeString("x", ((long)Math.Round(e.X * EmuPerUnit)).ToString());
            w.WriteAttributeString("y", ((long)Math.Round(e.Y * EmuPerUnit)).ToString());
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", A);
            w.WriteAttributeString("cx", ((long)Math.Round(e.W * EmuPerUnit)).ToString());
            w.WriteAttributeString("cy", ((long)Math.Round(e.H * EmuPerUnit)).ToString());
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "graphic", A);
            w.WriteStartElement("a", "graphicData", A);
            w.WriteAttributeString("uri", ChartUri);
            w.WriteStartElement("c", "chart", C);
            w.WriteAttributeString("r", "id", R, relId ?? "");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static byte[] BuildChartWorkbook(ShEle e)
        {
            var wb = Workbook.CreateBlank();
            var sh = wb.Current;
            sh.SetRaw(0, 0, "分类");
            sh.SetRaw(0, 1, string.IsNullOrEmpty(e.ChartSeriesName) ? "数值" : e.ChartSeriesName);
            int n = Math.Min(e.ChartCats.Count, e.ChartVals.Count);
            for (int i = 0; i < n; i++)
            {
                sh.SetRaw(i + 1, 0, e.ChartCats[i]);
                sh.SetRaw(i + 1, 1, e.ChartVals[i].ToString("R", CultureInfo.InvariantCulture));
            }
            return XlsxIO.ToBytes(wb);
        }

        private static void WritePptChartPart(PackagePart part, ShEle e, string embedRelId)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("c", "chartSpace", C);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);
                PptVal(w, "roundedCorners", "0");
                w.WriteStartElement("c", "chart", C);
                if (!string.IsNullOrWhiteSpace(e.ChartTitle))
                {
                    w.WriteStartElement("c", "title", C);
                    w.WriteStartElement("c", "tx", C);
                    w.WriteStartElement("c", "rich", C);
                    w.WriteStartElement("a", "bodyPr", A); w.WriteEndElement();
                    w.WriteStartElement("a", "lstStyle", A); w.WriteEndElement();
                    w.WriteStartElement("a", "p", A);
                    w.WriteStartElement("a", "r", A);
                    w.WriteStartElement("a", "rPr", A);
                    w.WriteAttributeString("lang", "zh-CN"); w.WriteAttributeString("sz", "1400"); w.WriteAttributeString("b", "1");
                    w.WriteEndElement();
                    w.WriteStartElement("a", "t", A); w.WriteString(e.ChartTitle); w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteStartElement("a", "endParaRPr", A); w.WriteAttributeString("lang", "zh-CN"); w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    PptVal(w, "overlay", "0");
                    w.WriteEndElement();
                }
                w.WriteStartElement("c", "plotArea", C);
                w.WriteStartElement("c", "layout", C); w.WriteEndElement();
                WritePptChartType(w, e);
                if (e.ChartKind != PptChartKind.Pie)
                {
                    WritePptCatAxis(w);
                    WritePptValAxis(w);
                }
                w.WriteEndElement();
                if (e.ChartLegend)
                {
                    w.WriteStartElement("c", "legend", C);
                    PptVal(w, "legendPos", "r");
                    PptVal(w, "overlay", "0");
                    w.WriteEndElement();
                }
                PptVal(w, "plotVisOnly", "1");
                PptVal(w, "dispBlanksAs", "gap");
                w.WriteEndElement();
                if (embedRelId != null)
                {
                    w.WriteStartElement("c", "externalData", C);
                    w.WriteAttributeString("r", "id", R, embedRelId);
                    PptVal(w, "autoUpdate", "0");
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WritePptChartType(XmlWriter w, ShEle e)
        {
            string root;
            switch (e.ChartKind)
            {
                case PptChartKind.Line: root = "lineChart"; break;
                case PptChartKind.Pie: root = "pieChart"; break;
                case PptChartKind.Area: root = "areaChart"; break;
                case PptChartKind.Bar: root = "barChart"; break;
                default: root = "barChart"; break;
            }
            w.WriteStartElement("c", root, C);
            if (root == "barChart")
            {
                PptVal(w, "barDir", e.ChartKind == PptChartKind.Bar ? "bar" : "col");
                PptVal(w, "grouping", "clustered");
                PptVal(w, "varyColors", "0");
            }
            else if (root == "lineChart" || root == "areaChart")
            {
                PptVal(w, "grouping", "standard");
                PptVal(w, "varyColors", "0");
            }
            else PptVal(w, "varyColors", "1");

            WritePptSeries(w, e, root);
            if (root == "pieChart") PptVal(w, "firstSliceAng", "0");
            if (root == "barChart") { PptVal(w, "gapWidth", "60"); PptVal(w, "overlap", "0"); }
            if (root != "pieChart")
            {
                w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "111111111"); w.WriteEndElement();
                w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "222222222"); w.WriteEndElement();
            }
            w.WriteEndElement();
        }

        private static void WritePptSeries(XmlWriter w, ShEle e, string root)
        {
            int n = Math.Min(e.ChartCats.Count, e.ChartVals.Count);
            w.WriteStartElement("c", "ser", C);
            PptVal(w, "idx", "0");
            PptVal(w, "order", "0");
            w.WriteStartElement("c", "tx", C);
            w.WriteElementString("c", "v", C, string.IsNullOrEmpty(e.ChartSeriesName) ? "数值" : e.ChartSeriesName);
            w.WriteEndElement();
            w.WriteStartElement("c", "spPr", C);
            w.WriteStartElement("a", "solidFill", A);
            w.WriteStartElement("a", "srgbClr", A); w.WriteAttributeString("val", "00D09C"); w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "ln", A); w.WriteAttributeString("w", "9525");
            w.WriteStartElement("a", "solidFill", A);
            w.WriteStartElement("a", "srgbClr", A); w.WriteAttributeString("val", "00A87F"); w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            if (root == "lineChart")
            {
                w.WriteStartElement("c", "marker", C);
                PptVal(w, "symbol", "circle"); PptVal(w, "size", "5");
                w.WriteEndElement();
            }
            w.WriteStartElement("c", "cat", C);
            w.WriteStartElement("c", "strLit", C);
            PptVal(w, "ptCount", n.ToString());
            for (int i = 0; i < n; i++)
            {
                w.WriteStartElement("c", "pt", C); w.WriteAttributeString("idx", i.ToString());
                w.WriteElementString("c", "v", C, e.ChartCats[i]); w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("c", "val", C);
            w.WriteStartElement("c", "numLit", C);
            w.WriteElementString("c", "formatCode", C, "General");
            PptVal(w, "ptCount", n.ToString());
            for (int i = 0; i < n; i++)
            {
                w.WriteStartElement("c", "pt", C); w.WriteAttributeString("idx", i.ToString());
                w.WriteElementString("c", "v", C, e.ChartVals[i].ToString("R", CultureInfo.InvariantCulture)); w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            if (root == "lineChart") PptVal(w, "smooth", "0");
            w.WriteEndElement();
        }

        private static void WritePptCatAxis(XmlWriter w)
        {
            w.WriteStartElement("c", "catAx", C);
            w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "111111111"); w.WriteEndElement();
            w.WriteStartElement("c", "scaling", C); PptVal(w, "orientation", "minMax"); w.WriteEndElement();
            PptVal(w, "delete", "0"); PptVal(w, "axPos", "b");
            PptVal(w, "majorTickMark", "out"); PptVal(w, "minorTickMark", "none"); PptVal(w, "tickLblPos", "nextTo");
            w.WriteStartElement("c", "crossAx", C); w.WriteAttributeString("val", "222222222"); w.WriteEndElement();
            PptVal(w, "crosses", "autoZero"); PptVal(w, "auto", "1"); PptVal(w, "lblAlgn", "ctr");
            PptVal(w, "lblOffset", "100"); PptVal(w, "noMultiLvlLbl", "0");
            w.WriteEndElement();
        }

        private static void WritePptValAxis(XmlWriter w)
        {
            w.WriteStartElement("c", "valAx", C);
            w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "222222222"); w.WriteEndElement();
            w.WriteStartElement("c", "scaling", C); PptVal(w, "orientation", "minMax"); w.WriteEndElement();
            PptVal(w, "delete", "0"); PptVal(w, "axPos", "l");
            w.WriteStartElement("c", "majorGridlines", C); w.WriteEndElement();
            w.WriteStartElement("c", "numFmt", C);
            w.WriteAttributeString("formatCode", "General"); w.WriteAttributeString("sourceLinked", "1");
            w.WriteEndElement();
            PptVal(w, "majorTickMark", "out"); PptVal(w, "minorTickMark", "none"); PptVal(w, "tickLblPos", "nextTo");
            w.WriteStartElement("c", "crossAx", C); w.WriteAttributeString("val", "111111111"); w.WriteEndElement();
            PptVal(w, "crosses", "autoZero"); PptVal(w, "crossBetween", "midCat");
            w.WriteEndElement();
        }

        private static void PptVal(XmlWriter w, string local, string value)
        {
            w.WriteStartElement("c", local, C);
            w.WriteAttributeString("val", value);
            w.WriteEndElement();
        }

        private static void WriteTransition(XmlWriter w, SlideTransition t)
        {
            if (t == SlideTransition.None) return;
            w.WriteStartElement("p", "transition", P);
            w.WriteAttributeString("spd", "med");
            if (t == SlideTransition.Fade)
            {
                w.WriteStartElement("p", "fade", P);
                w.WriteEndElement();
            }
            else if (t == SlideTransition.Push)
            {
                w.WriteStartElement("p", "push", P);
                w.WriteAttributeString("dir", "l");
                w.WriteEndElement();
            }
            else
            {
                w.WriteStartElement("p", "wipe", P);
                w.WriteAttributeString("dir", "l");
                w.WriteEndElement();
            }
            w.WriteEndElement();
        }

        private static string NormalizeImageExt(string ext)
        {
            ext = (ext ?? "").Trim().ToLowerInvariant().TrimStart('.');
            if (ext == "jpg" || ext == "jpeg") return "jpg";
            if (ext == "gif" || ext == "bmp" || ext == "tif" || ext == "tiff") return ext == "tiff" ? "tif" : ext;
            return "png";
        }

        private static string ImageContentType(string ext)
        {
            switch (ext)
            {
                case "jpg": return "image/jpeg";
                case "gif": return "image/gif";
                case "bmp": return "image/bmp";
                case "tif": return "image/tiff";
                default: return "image/png";
            }
        }

        private static void WritePicture(XmlWriter w, ShEle e, int id, string relId)
        {
            w.WriteStartElement("p", "pic", P);
            w.WriteStartElement("p", "nvPicPr", P);
            w.WriteStartElement("p", "cNvPr", P);
            w.WriteAttributeString("id", id.ToString());
            w.WriteAttributeString("name", (string.IsNullOrEmpty(e.ImageName) ? "Picture" : e.ImageName) + " " + id);
            w.WriteAttributeString("descr", e.ImageName ?? "图片");
            w.WriteEndElement();
            w.WriteStartElement("p", "cNvPicPr", P);
            w.WriteStartElement("a", "picLocks", A);
            w.WriteAttributeString("noChangeAspect", "1");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "blipFill", P);
            w.WriteStartElement("a", "blip", A);
            if (!string.IsNullOrEmpty(relId)) w.WriteAttributeString("r", "embed", R, relId);
            if (e.Transparency > 0)
            {
                w.WriteStartElement("a", "alphaModFix", A);
                w.WriteAttributeString("amt", ((100 - e.Transparency) * 1000).ToString());
                w.WriteEndElement();
            }
            if (e.Grayscale) w.WriteStartElement("a", "grayscl", A);
            if (e.Grayscale) w.WriteEndElement();
            if (e.Brightness != 0 || e.Contrast != 0)
            {
                w.WriteStartElement("a", "lum", A);
                w.WriteAttributeString("bright", (e.Brightness * 1000).ToString());
                w.WriteAttributeString("contrast", (e.Contrast * 1000).ToString());
                w.WriteEndElement();
            }
            w.WriteEndElement();
            if (e.CropLeft > 0f || e.CropTop > 0f || e.CropRight > 0f || e.CropBottom > 0f)
            {
                w.WriteStartElement("a", "srcRect", A);
                if (e.CropLeft > 0f) w.WriteAttributeString("l", ((int)Math.Round(e.CropLeft * 100000f)).ToString());
                if (e.CropTop > 0f) w.WriteAttributeString("t", ((int)Math.Round(e.CropTop * 100000f)).ToString());
                if (e.CropRight > 0f) w.WriteAttributeString("r", ((int)Math.Round(e.CropRight * 100000f)).ToString());
                if (e.CropBottom > 0f) w.WriteAttributeString("b", ((int)Math.Round(e.CropBottom * 100000f)).ToString());
                w.WriteEndElement();
            }
            w.WriteStartElement("a", "stretch", A);
            w.WriteStartElement("a", "fillRect", A);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "spPr", P);
            WriteXfrm(w, e);
            w.WriteStartElement("a", "prstGeom", A);
            w.WriteAttributeString("prst", "rect");
            w.WriteStartElement("a", "avLst", A);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "ln", A);
            if (e.BorderWidth > 0)
            {
                w.WriteAttributeString("w", ((long)Math.Round(e.BorderWidth * 12700f)).ToString());
                w.WriteStartElement("a", "solidFill", A);
                w.WriteStartElement("a", "srgbClr", A);
                w.WriteAttributeString("val", Theme.Hex(e.BorderColor));
                w.WriteEndElement();
                w.WriteEndElement();
            }
            else
            {
                w.WriteStartElement("a", "noFill", A);
                w.WriteEndElement();
            }
            w.WriteEndElement();
            if (e.Shadow)
            {
                w.WriteStartElement("a", "effectLst", A);
                w.WriteStartElement("a", "outerShdw", A);
                w.WriteAttributeString("blurRad", "63500");
                w.WriteAttributeString("dist", "50800");
                w.WriteAttributeString("dir", "2700000");
                w.WriteStartElement("a", "srgbClr", A);
                w.WriteAttributeString("val", "000000");
                w.WriteStartElement("a", "alpha", A);
                w.WriteAttributeString("val", "28000");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static long Emu(float v)
        {
            return (long)Math.Round(v * EmuPerUnit);
        }

        private static void WriteSmartArtGroup(XmlWriter w, ShEle e, int id)
        {
            Color acc = e.SmartAccent.A == 0 ? Color.FromArgb(0, 208, 156) : e.SmartAccent;
            w.WriteStartElement("p", "grpSp", P);
            w.WriteStartElement("p", "nvGrpSpPr", P);
            WriteCnvPr(w, id, "SmartArt " + id);
            w.WriteStartElement("p", "cNvGrpSpPr", P);
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "grpSpPr", P);
            w.WriteStartElement("a", "xfrm", A);
            w.WriteStartElement("a", "off", A);
            w.WriteAttributeString("x", Emu(e.X).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("y", Emu(e.Y).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", A);
            w.WriteAttributeString("cx", Emu(e.W).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("cy", Emu(e.H).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteStartElement("a", "chOff", A);
            w.WriteAttributeString("x", Emu(e.X).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("y", Emu(e.Y).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteStartElement("a", "chExt", A);
            w.WriteAttributeString("cx", Emu(e.W).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("cy", Emu(e.H).ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();

            var items = e.SmartItems;
            if (items.Count == 0) items.Add("SmartArt");
            int n = items.Count;
            int cid = id * 100 + 2;
            if (e.SmartLayout == SmartLayoutKind.List)
            {
                float pad = 10, gap = 8;
                float h = Math.Max(24, (e.H - pad * 2 - gap * (n - 1)) / n);
                for (int i = 0; i < n; i++)
                    WriteSmartBox(w, cid++, items[i], e.X + pad, e.Y + pad + i * (h + gap), e.W - pad * 2, h, acc, 14, ShAlign.Center);
            }
            else if (e.SmartLayout == SmartLayoutKind.Process)
            {
                float pad = 10, gap = 10;
                float bw = Math.Max(30, (e.W - pad * 2 - gap * (n - 1)) / n);
                float bh = Math.Max(40, e.H - pad * 2 - 20);
                for (int i = 0; i < n; i++)
                    WriteSmartBox(w, cid++, (i + 1) + "  " + items[i], e.X + pad + i * (bw + gap), e.Y + pad + 10, bw, bh, acc, 14, ShAlign.Center);
            }
            else if (e.SmartLayout == SmartLayoutKind.Cycle)
            {
                float cx = e.X + e.W / 2f, cy = e.Y + e.H / 2f;
                float rad = Math.Min(e.W, e.H) * 0.31f;
                float bw = Math.Min(160, e.W * 0.26f), bh = Math.Min(64, e.H * 0.22f);
                for (int i = 0; i < n; i++)
                {
                    float ang = (float)(-Math.PI / 2 + i * 2 * Math.PI / n);
                    float x = cx + (float)Math.Cos(ang) * rad - bw / 2;
                    float y = cy + (float)Math.Sin(ang) * rad - bh / 2;
                    WriteSmartBox(w, cid++, items[i], x, y, bw, bh, acc, 14, ShAlign.Center);
                }
            }
            else
            {
                float pad = 8;
                float rootW = Math.Min(e.W * 0.36f, 360), rootH = Math.Min(e.H * 0.24f, 72);
                WriteSmartBox(w, cid++, items[0], e.X + (e.W - rootW) / 2, e.Y + pad, rootW, rootH, acc, 15, ShAlign.Center);
                int kids = Math.Min(n - 1, 6);
                if (kids > 0)
                {
                    float gap = 10;
                    float kw = (e.W - pad * 2 - gap * (kids - 1)) / kids;
                    float kh = Math.Min(e.H * 0.28f, 72);
                    float ky = e.Y + e.H - pad - kh;
                    for (int i = 0; i < kids; i++)
                        WriteSmartBox(w, cid++, items[i + 1], e.X + pad + i * (kw + gap), ky, kw, kh, acc, 14, ShAlign.Center);
                }
            }

            w.WriteStartElement("p", "extLst", P);
            w.WriteStartElement("p", "ext", P);
            w.WriteAttributeString("uri", "{6F5A1E11-NOVA-SMARTART}");
            w.WriteStartElement("nova", "smartart", "urn:novaoffice:smartart");
            w.WriteAttributeString("layout", e.SmartLayout.ToString());
            w.WriteAttributeString("accent", Theme.Hex(acc));
            foreach (var it in items)
            {
                w.WriteStartElement("nova", "item", "urn:novaoffice:smartart");
                w.WriteString(it ?? "");
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteSmartBox(XmlWriter w, int id, string text, float x, float y, float wd, float ht, Color acc, float size, ShAlign align)
        {
            var box = new ShEle
            {
                Kind = ShKind.Text, X = x, Y = y, W = wd, H = ht,
                Text = text ?? "", FontSize = size, Color = Color.Black,
                Fill = Color.FromArgb(31, acc.R, acc.G, acc.B), Line = acc, Align = align
            };
            WriteShape(w, box, id);
        }

        private static void WriteShape(XmlWriter w, ShEle e, int id)
        {
            if (e.Kind == ShKind.Line)
            {
                w.WriteStartElement("p", "cxnSp", P);
                w.WriteStartElement("p", "nvCxnSpPr", P);
                WriteCnvPr(w, id, "Line " + id);
                w.WriteStartElement("p", "cNvCxnSpPr", P);
                w.WriteEndElement();
                w.WriteStartElement("p", "nvPr", P);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("p", "spPr", P);
                WriteXfrm(w, e);
                w.WriteStartElement("a", "prstGeom", A);
                w.WriteAttributeString("prst", "line");
                w.WriteStartElement("a", "avLst", A);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("a", "ln", A);
                w.WriteAttributeString("w", "19050");
                WriteLineFill(w, e.Line == Color.Transparent ? Color.FromArgb(24, 26, 30) : e.Line);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
                return;
            }

            w.WriteStartElement("p", "sp", P);
            w.WriteStartElement("p", "nvSpPr", P);
            WriteCnvPr(w, id, (e.Kind == ShKind.Text ? "TextBox " : "Shape ") + id);
            w.WriteStartElement("p", "cNvSpPr", P);
            if (e.Kind == ShKind.Text) w.WriteAttributeString("txBox", "1");
            w.WriteEndElement();
            w.WriteStartElement("p", "nvPr", P);
            if (!string.IsNullOrEmpty(e.Placeholder))
            {
                w.WriteStartElement("p", "ph", P);
                w.WriteAttributeString("type", PhType(e.Placeholder));
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "spPr", P);
            WriteXfrm(w, e);
            w.WriteStartElement("a", "prstGeom", A);
            w.WriteAttributeString("prst", e.Kind == ShKind.Ellipse ? "ellipse" : "rect");
            w.WriteStartElement("a", "avLst", A);
            w.WriteEndElement();
            w.WriteEndElement();

            if (e.Fill == Color.Transparent || e.Fill.A == 0)
            {
                w.WriteStartElement("a", "noFill", A);
                w.WriteEndElement();
            }
            else
            {
                w.WriteStartElement("a", "solidFill", A);
                w.WriteStartElement("a", "srgbClr", A);
                w.WriteAttributeString("val", Theme.Hex(e.Fill));
                w.WriteEndElement();
                w.WriteEndElement();
            }

            w.WriteStartElement("a", "ln", A);
            if (e.Line == Color.Transparent || e.Line.A == 0)
            {
                w.WriteStartElement("a", "noFill", A);
                w.WriteEndElement();
            }
            else
            {
                w.WriteAttributeString("w", "12700");
                WriteLineFill(w, e.Line);
            }
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("p", "txBody", P);
            w.WriteStartElement("a", "bodyPr", A);
            w.WriteAttributeString("wrap", "square");
            w.WriteAttributeString("lIns", "91440");
            w.WriteAttributeString("tIns", "45720");
            w.WriteAttributeString("rIns", "91440");
            w.WriteAttributeString("bIns", "45720");
            w.WriteAttributeString("anchor", e.Kind == ShKind.Text ? "t" : "ctr");
            w.WriteEndElement();
            w.WriteStartElement("a", "lstStyle", A);
            w.WriteEndElement();

            string text = e.Text ?? "";
            string[] paras = text.Split('\n');
            if (paras.Length == 0) paras = new string[] { "" };
            foreach (var line in paras)
            {
                w.WriteStartElement("a", "p", A);
                w.WriteStartElement("a", "pPr", A);
                w.WriteAttributeString("algn", e.Align == ShAlign.Center ? "ctr" : (e.Align == ShAlign.Right ? "r" : "l"));
                w.WriteEndElement();
                w.WriteStartElement("a", "r", A);
                w.WriteStartElement("a", "rPr", A);
                w.WriteAttributeString("lang", "zh-CN");
                w.WriteAttributeString("sz", ((int)Math.Round(e.FontSize * 75)).ToString());
                w.WriteAttributeString("b", e.Bold ? "1" : "0");
                w.WriteAttributeString("i", e.Italic ? "1" : "0");
                w.WriteAttributeString("dirty", "0");
                w.WriteStartElement("a", "solidFill", A);
                w.WriteStartElement("a", "srgbClr", A);
                w.WriteAttributeString("val", Theme.Hex(e.Color));
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("a", "latin", A);
                w.WriteAttributeString("typeface", "Microsoft YaHei");
                w.WriteEndElement();
                w.WriteStartElement("a", "ea", A);
                w.WriteAttributeString("typeface", "Microsoft YaHei");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("a", "t", A);
                w.WriteString(line);
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("a", "endParaRPr", A);
                w.WriteAttributeString("lang", "zh-CN");
                w.WriteAttributeString("sz", ((int)Math.Round(e.FontSize * 75)).ToString());
                w.WriteEndElement();
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteLineFill(XmlWriter w, Color c)
        {
            w.WriteStartElement("a", "solidFill", A);
            w.WriteStartElement("a", "srgbClr", A);
            w.WriteAttributeString("val", Theme.Hex(c));
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteStartElement("a", "prstDash", A);
            w.WriteAttributeString("val", "solid");
            w.WriteEndElement();
        }

        private static void WriteCnvPr(XmlWriter w, int id, string name)
        {
            w.WriteStartElement("p", "cNvPr", P);
            w.WriteAttributeString("id", id.ToString());
            w.WriteAttributeString("name", name);
            w.WriteEndElement();
        }

        private static void WriteXfrm(XmlWriter w, ShEle e)
        {
            w.WriteStartElement("a", "xfrm", A);
            if (e.FlipH) w.WriteAttributeString("flipH", "1");
            if (e.FlipV) w.WriteAttributeString("flipV", "1");
            w.WriteStartElement("a", "off", A);
            w.WriteAttributeString("x", Emu(Math.Max(0, e.X)).ToString());
            w.WriteAttributeString("y", Emu(Math.Max(0, e.Y)).ToString());
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", A);
            w.WriteAttributeString("cx", Emu(Math.Max(1, e.W)).ToString());
            w.WriteAttributeString("cy", Emu(Math.Max(1, e.H)).ToString());
            w.WriteEndElement();
            w.WriteEndElement();
        }

        // ---------------- 读 ----------------

        public static Deck Load(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                return Load(fs);
        }

        public static Deck Load(Stream stream)
        {
            var deck = new Deck();
            using (var pkg = Package.Open(stream, FileMode.Open, FileAccess.Read))
            {
                PackagePart pres;
                var rels = pkg.GetRelationshipsByType(OfficeDocRel);
                pres = pkg.GetPart(new Uri("/ppt/presentation.xml", UriKind.Relative));
                var slideParts = new List<PackagePart>();
                var presDoc = new XmlDocument();
                using (var s = pres.GetStream(FileMode.Open, FileAccess.Read)) presDoc.Load(s);
                try
                {
                    foreach (var rel in pres.GetRelationshipsByType(MasterRel))
                    {
                        var mp = pkg.GetPart(PackUriHelper.ResolvePartUri(pres.Uri, rel.TargetUri));
                        if (mp != null) deck.Master = ReadMaster(mp);
                        break;
                    }
                }
                catch { }

                var relMap = new Dictionary<string, PackagePart>();
                foreach (var rel in pres.GetRelationships())
                    if (rel.RelationshipType == SlideRel)
                        try { relMap[rel.Id] = pkg.GetPart(PackUriHelper.ResolvePartUri(pres.Uri, rel.TargetUri)); } catch { }

                foreach (XmlNode n in presDoc.GetElementsByTagName("sldId", P))
                {
                    var el = (XmlElement)n;
                    string rid = null;
                    foreach (XmlAttribute at in el.Attributes)
                        if (at.LocalName == "id" && at.NamespaceURI == R) rid = at.Value;
                    if (rid != null && relMap.ContainsKey(rid)) slideParts.Add(relMap[rid]);
                }

                foreach (var part in slideParts)
                {
                    var page = new SlidePage();
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);

                    var images = new Dictionary<string, ImageBlob>();
                    var charts = new Dictionary<string, ShEle>();
                    foreach (var rel in part.GetRelationships())
                    {
                        if (rel.RelationshipType == ChartRel)
                        {
                            try
                            {
                                var target = pkg.GetPart(PackUriHelper.ResolvePartUri(part.Uri, rel.TargetUri));
                                var chart = ReadPptChartPart(target);
                                if (chart != null) charts[rel.Id] = chart;
                            }
                            catch { }
                            continue;
                        }
                        if (rel.RelationshipType != ImageRel) continue;
                        try
                        {
                            var target = pkg.GetPart(PackUriHelper.ResolvePartUri(part.Uri, rel.TargetUri));
                            using (var s = target.GetStream(FileMode.Open, FileAccess.Read))
                            using (var ms = new MemoryStream())
                            {
                                s.CopyTo(ms);
                                images[rel.Id] = new ImageBlob { Data = ms.ToArray(), Ext = ExtFromPart(target) };
                            }
                        }
                        catch { }
                    }

                    ReadSlide(doc, page, images, charts);
                    page.Notes = ReadNotes(pkg, part);
                    deck.Pages.Add(page);
                }
            }
            if (deck.Pages.Count == 0) deck.Pages.Add(new SlidePage());
            deck.Active = 0;
            return deck;
        }

        private static SlideMaster ReadMaster(PackagePart part)
        {
            var master = new SlideMaster();
            var doc = new XmlDocument();
            using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
            var bg = doc.GetElementsByTagName("bg", P);
            if (bg.Count > 0)
            {
                var srgb = ((XmlElement)bg[0]).GetElementsByTagName("srgbClr", A);
                if (srgb.Count > 0) master.Bg = Theme.FromHex(((XmlElement)srgb[0]).GetAttribute("val"), Color.White);
            }
            var tree = doc.GetElementsByTagName("spTree", P);
            if (tree.Count == 0) return master;
            foreach (XmlNode n in tree[0].ChildNodes)
            {
                if (!(n is XmlElement) || n.LocalName != "sp") continue;
                var el = (XmlElement)n;
                var ph = el.GetElementsByTagName("ph", P);
                if (ph.Count == 0) continue;
                string t = ((XmlElement)ph[0]).GetAttribute("type");
                var mp = new MasterPlaceholder
                {
                    Type = t == "ftr" ? "footer" : t == "sldNum" ? "slideNumber" : t == "body" ? "body" : "title"
                };
                var xfrm = el.GetElementsByTagName("xfrm", A);
                if (xfrm.Count > 0)
                {
                    var off = ((XmlElement)xfrm[0]).GetElementsByTagName("off", A);
                    var ext = ((XmlElement)xfrm[0]).GetElementsByTagName("ext", A);
                    if (off.Count > 0) { mp.X = ParseEmu(((XmlElement)off[0]).GetAttribute("x")); mp.Y = ParseEmu(((XmlElement)off[0]).GetAttribute("y")); }
                    if (ext.Count > 0) { mp.W = ParseEmu(((XmlElement)ext[0]).GetAttribute("cx")); mp.H = ParseEmu(((XmlElement)ext[0]).GetAttribute("cy")); }
                }
                var epr = el.GetElementsByTagName("endParaRPr", A);
                if (epr.Count > 0)
                {
                    int sz;
                    if (int.TryParse(((XmlElement)epr[0]).GetAttribute("sz"), out sz)) mp.FontSize = sz / 100f;
                }
                master.Placeholders.Add(mp);
            }
            return master;
        }

        private static string ReadNotes(Package pkg, PackagePart slide)
        {
            try
            {
                foreach (var rel in slide.GetRelationshipsByType(NotesSlideRel))
                {
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(slide.Uri, rel.TargetUri));
                    if (part == null) continue;
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                    var shapes = doc.GetElementsByTagName("sp", P);
                    var sb = new StringBuilder();
                    foreach (XmlNode sn in shapes)
                    {
                        var shape = sn as XmlElement;
                        if (shape == null) continue;
                        var texts = shape.GetElementsByTagName("t", A);
                        foreach (XmlNode tn in texts) sb.Append(tn.InnerText);
                    }
                    return sb.ToString();
                }
            }
            catch { }
            return "";
        }

        private static void ReadTableFrame(XmlElement frame, XmlElement tbl, SlidePage page)
        {
            var el = new ShEle { Kind = ShKind.Table, X = 180, Y = 240, W = 800, H = 300 };
            var xfrm = FirstLocal(frame, "xfrm");
            if (xfrm != null)
            {
                var off = FirstLocal(xfrm, "off");
                var ext = FirstLocal(xfrm, "ext");
                if (off != null)
                {
                    el.X = (float)(ReadLong(off, "x") / 9525.0);
                    el.Y = (float)(ReadLong(off, "y") / 9525.0);
                }
                if (ext != null)
                {
                    el.W = (float)(ReadLong(ext, "cx") / 9525.0);
                    el.H = (float)(ReadLong(ext, "cy") / 9525.0);
                }
            }

            var grid = FirstLocal(tbl, "tblGrid");
            if (grid != null)
            {
                foreach (XmlNode g in grid.ChildNodes)
                {
                    if (!(g is XmlElement) || ((XmlElement)g).LocalName != "gridCol") continue;
                    el.TableColWidths.Add((float)(ReadLong((XmlElement)g, "w") / 9525.0));
                }
            }
            var rows = new List<XmlElement>();
            foreach (XmlNode rn in tbl.ChildNodes)
            {
                if (!(rn is XmlElement) || ((XmlElement)rn).LocalName != "tr") continue;
                rows.Add((XmlElement)rn);
            }
            el.TableRows = Math.Max(1, rows.Count);
            el.TableCols = Math.Max(1, el.TableColWidths.Count);
            if (el.TableColWidths.Count == 0) for (int c = 0; c < el.TableCols; c++) el.TableColWidths.Add(el.W / el.TableCols);
            for (int i = 0; i < rows.Count; i++)
                el.TableRowHeights.Add((float)(ReadLong(rows[i], "h") / 9525.0));
            while (el.TableRowHeights.Count < el.TableRows) el.TableRowHeights.Add(el.H / el.TableRows);
            el.EnsureTable();
            el.TableCells.Clear();
            el.TableCells.Capacity = el.TableRows * el.TableCols;

            for (int r = 0; r < el.TableRows; r++)
            {
                var tcs = new List<XmlElement>();
                foreach (XmlNode cn in rows[r].ChildNodes)
                {
                    if (!(cn is XmlElement) || ((XmlElement)cn).LocalName != "tc") continue;
                    tcs.Add((XmlElement)cn);
                }
                for (int c = 0; c < el.TableCols; c++)
                {
                    string text = "";
                    if (c < tcs.Count)
                    {
                        var parts = new List<string>();
                        foreach (XmlNode t in tcs[c].GetElementsByTagName("t", A))
                            if (!string.IsNullOrEmpty(t.InnerText)) parts.Add(t.InnerText);
                        text = string.Join(" ", parts.ToArray());
                        if (r == 0 && c == 0)
                        {
                            var tcPr = FirstLocal(tcs[c], "tcPr");
                            if (tcPr != null)
                            {
                                foreach (XmlNode fillNode in tcPr.ChildNodes)
                                {
                                    if (!(fillNode is XmlElement) || fillNode.LocalName != "solidFill") continue;
                                    var srgb = ((XmlElement)fillNode).GetElementsByTagName("srgbClr", A);
                                    if (srgb.Count > 0)
                                        el.TableHeaderFill = Theme.FromHex(((XmlElement)srgb[0]).GetAttribute("val"), el.TableHeaderFill);
                                    break;
                                }
                            }
                        }
                    }
                    el.TableCells.Add(text);
                }
            }
            for (int i = 0; i < el.TableCells.Count; i++) if (el.TableCells[i] == null) el.TableCells[i] = "";
            page.Elements.Add(el);
        }

        private static void ReadGraphicFrame(XmlElement frame, SlidePage page, Dictionary<string, ShEle> charts)
        {
            var tbls = frame.GetElementsByTagName("tbl", A);
            if (tbls.Count > 0)
            {
                ReadTableFrame(frame, (XmlElement)tbls[0], page);
                return;
            }
            string rid = null;
            foreach (XmlNode cn in frame.GetElementsByTagName("chart", C))
            {
                var ce = (XmlElement)cn;
                foreach (XmlAttribute at in ce.Attributes)
                    if (at.LocalName == "id" && at.NamespaceURI == R) rid = at.Value;
                break;
            }
            if (rid == null || charts == null || !charts.ContainsKey(rid)) return;
            var el = charts[rid].Clone();

            var xfrm = FirstLocal(frame, "xfrm");
            if (xfrm != null)
            {
                var off = FirstLocal(xfrm, "off");
                var ext = FirstLocal(xfrm, "ext");
                if (off != null)
                {
                    el.X = (float)(ReadLong(off, "x") / 9525.0);
                    el.Y = (float)(ReadLong(off, "y") / 9525.0);
                }
                if (ext != null)
                {
                    el.W = (float)(ReadLong(ext, "cx") / 9525.0);
                    el.H = (float)(ReadLong(ext, "cy") / 9525.0);
                }
            }
            page.Elements.Add(el);
        }

        private static ShEle ReadPptChartPart(PackagePart part)
        {
            try
            {
                var doc = new XmlDocument();
                using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                var el = new ShEle { Kind = ShKind.Chart, ChartTitle = "" };

                if (doc.GetElementsByTagName("lineChart", C).Count > 0) el.ChartKind = PptChartKind.Line;
                else if (doc.GetElementsByTagName("pieChart", C).Count > 0) el.ChartKind = PptChartKind.Pie;
                else if (doc.GetElementsByTagName("areaChart", C).Count > 0) el.ChartKind = PptChartKind.Area;
                else if (doc.GetElementsByTagName("barChart", C).Count > 0)
                {
                    string dir = "";
                    var bars = doc.GetElementsByTagName("barDir", C);
                    if (bars.Count > 0) dir = ((XmlElement)bars[0]).GetAttribute("val");
                    el.ChartKind = dir == "bar" ? PptChartKind.Bar : PptChartKind.Column;
                }

                var title = doc.GetElementsByTagName("title", C);
                if (title.Count > 0)
                    foreach (XmlNode t in ((XmlElement)title[0]).GetElementsByTagName("t", A))
                    { el.ChartTitle = t.InnerText; break; }
                el.ChartLegend = doc.GetElementsByTagName("legend", C).Count > 0;

                var sers = doc.GetElementsByTagName("ser", C);
                if (sers.Count > 0)
                {
                    var ser = (XmlElement)sers[0];
                    var cat = FirstLocal(ser, "cat");
                    if (cat != null)
                    {
                        foreach (XmlNode v in cat.GetElementsByTagName("v", C)) el.ChartCats.Add(v.InnerText);
                    }
                    var val = FirstLocal(ser, "val");
                    if (val != null)
                    {
                        foreach (XmlNode v in val.GetElementsByTagName("v", C))
                        {
                            double d = 0;
                            double.TryParse(v.InnerText, NumberStyles.Any, CultureInfo.InvariantCulture, out d);
                            el.ChartVals.Add(d);
                        }
                    }
                }
                if (el.ChartCats.Count == 0 && el.ChartVals.Count > 0)
                    for (int i = 0; i < el.ChartVals.Count; i++) el.ChartCats.Add("项目 " + (i + 1));
                return el;
            }
            catch { return null; }
        }

        private static XmlElement FirstLocal(XmlElement parent, string local)
        {
            foreach (XmlNode n in parent.GetElementsByTagName("*"))
            {
                var e = n as XmlElement;
                if (e != null && e.LocalName == local) return e;
            }
            return null;
        }

        private static long ReadLong(XmlElement e, string attr)
        {
            long v = 0;
            long.TryParse(e.GetAttribute(attr), out v);
            return v;
        }

        private static void ReadSmartArtGroup(XmlElement group, SlidePage page)
        {
            var meta = group.GetElementsByTagName("smartart", "urn:novaoffice:smartart");
            if (meta.Count == 0) return;
            var me = (XmlElement)meta[0];
            var shape = new ShEle { Kind = ShKind.SmartArt };
            try { shape.SmartLayout = (SmartLayoutKind)Enum.Parse(typeof(SmartLayoutKind), me.GetAttribute("layout")); }
            catch { shape.SmartLayout = SmartLayoutKind.List; }
            shape.SmartAccent = Theme.FromHex(me.GetAttribute("accent"), Color.FromArgb(0, 208, 156));
            foreach (XmlNode n in me.ChildNodes)
                if (n is XmlElement && n.LocalName == "item") shape.SmartItems.Add(n.InnerText);

            var xfrm = group.GetElementsByTagName("xfrm", A);
            if (xfrm.Count > 0)
            {
                var off = ((XmlElement)xfrm[0]).GetElementsByTagName("off", A);
                var ext = ((XmlElement)xfrm[0]).GetElementsByTagName("ext", A);
                if (off.Count > 0)
                {
                    shape.X = ParseEmu(((XmlElement)off[0]).GetAttribute("x"));
                    shape.Y = ParseEmu(((XmlElement)off[0]).GetAttribute("y"));
                }
                if (ext.Count > 0)
                {
                    shape.W = ParseEmu(((XmlElement)ext[0]).GetAttribute("cx"));
                    shape.H = ParseEmu(((XmlElement)ext[0]).GetAttribute("cy"));
                }
            }
            page.Elements.Add(shape);
        }

        private static void ReadSlide(XmlDocument doc, SlidePage page, Dictionary<string, ImageBlob> images, Dictionary<string, ShEle> charts)
        {
            var bg = doc.GetElementsByTagName("bg", P);
            if (bg.Count > 0)
            {
                var srgb = ((XmlElement)bg[0]).GetElementsByTagName("srgbClr", A);
                if (srgb.Count > 0)
                    page.Bg = Theme.FromHex(((XmlElement)srgb[0]).GetAttribute("val"), Color.White);
            }

            var tr = doc.GetElementsByTagName("transition", P);
            if (tr.Count > 0)
            {
                var te = (XmlElement)tr[0];
                foreach (XmlNode n in te.ChildNodes)
                {
                    if (!(n is XmlElement)) continue;
                    var el = (XmlElement)n;
                    if (el.LocalName == "fade") page.Transition = SlideTransition.Fade;
                    else if (el.LocalName == "push") page.Transition = SlideTransition.Push;
                    else if (el.LocalName == "wipe") page.Transition = SlideTransition.Wipe;
                    else if (el.LocalName == "cut" || el.LocalName == "dissolve") page.Transition = SlideTransition.None;
                }
            }

            foreach (XmlNode n in doc.GetElementsByTagName("anim", "urn:novaoffice:anim"))
            {
                var ae = n as XmlElement;
                if (ae == null) continue;
                var a = new SlideAnim();
                int.TryParse(ae.GetAttribute("element"), out a.Element);
                int.TryParse(ae.GetAttribute("delay"), out a.DelayMs);
                int.TryParse(ae.GetAttribute("duration"), out a.DurationMs);
                if (a.DurationMs <= 0) a.DurationMs = 600;
                try { a.Effect = (AnimEffect)Enum.Parse(typeof(AnimEffect), ae.GetAttribute("effect")); }
                catch { a.Effect = AnimEffect.Fade; }
                page.Animations.Add(a);
            }

            var spTree = doc.GetElementsByTagName("spTree", P);
            if (spTree.Count == 0) return;

            foreach (XmlNode n in spTree[0].ChildNodes)
            {
                if (!(n is XmlElement)) continue;
                var el = (XmlElement)n;
                if (el.LocalName == "graphicFrame")
                {
                    ReadGraphicFrame(el, page, charts);
                    continue;
                }
                if (el.LocalName == "grpSp")
                {
                    ReadSmartArtGroup(el, page);
                    continue;
                }
                if (el.LocalName == "pic")
                {
                    ReadPicture(el, page, images);
                    continue;
                }
                if (el.LocalName != "sp" && el.LocalName != "cxnSp") continue;

                var shape = new ShEle();
                shape.Kind = el.LocalName == "cxnSp" ? ShKind.Line : ShKind.Text;

                var xfrm = el.GetElementsByTagName("xfrm", A);
                if (xfrm.Count > 0)
                {
                    var off = ((XmlElement)xfrm[0]).GetElementsByTagName("off", A);
                    var ext = ((XmlElement)xfrm[0]).GetElementsByTagName("ext", A);
                    if (off.Count > 0)
                    {
                        shape.X = ParseEmu(((XmlElement)off[0]).GetAttribute("x"));
                        shape.Y = ParseEmu(((XmlElement)off[0]).GetAttribute("y"));
                    }
                    if (ext.Count > 0)
                    {
                        shape.W = ParseEmu(((XmlElement)ext[0]).GetAttribute("cx"));
                        shape.H = ParseEmu(((XmlElement)ext[0]).GetAttribute("cy"));
                    }
                }

                var geom = el.GetElementsByTagName("prstGeom", A);
                if (geom.Count > 0)
                {
                    string prst = ((XmlElement)geom[0]).GetAttribute("prst");
                    if (prst == "ellipse") shape.Kind = ShKind.Ellipse;
                    else if (prst == "line") shape.Kind = ShKind.Line;
                    else if (el.LocalName == "sp") shape.Kind = ShKind.Text;
                }
                if (el.LocalName == "cxnSp") shape.Kind = ShKind.Line;

                var cNv = el.GetElementsByTagName("cNvSpPr", P);
                bool txBox = cNv.Count > 0 && ((XmlElement)cNv[0]).GetAttribute("txBox") == "1";
                if (txBox) shape.Kind = ShKind.Text;

                var fills = el.GetElementsByTagName("solidFill", A);
                int solidIndex = -1;
                foreach (XmlNode fn in el.ChildNodes)
                {
                    if (fn is XmlElement && fn.LocalName == "spPr")
                    {
                        var spPr = (XmlElement)fn;
                        foreach (XmlNode pn in spPr.ChildNodes)
                        {
                            if (!(pn is XmlElement)) continue;
                            var pe = (XmlElement)pn;
                            if (pe.LocalName == "solidFill")
                            {
                                var clr = pe.GetElementsByTagName("srgbClr", A);
                                if (clr.Count > 0)
                                    shape.Fill = Theme.FromHex(((XmlElement)clr[0]).GetAttribute("val"), Color.Transparent);
                            }
                            else if (pe.LocalName == "ln")
                            {
                                var sf = pe.GetElementsByTagName("solidFill", A);
                                if (sf.Count > 0)
                                {
                                    var clr = ((XmlElement)sf[0]).GetElementsByTagName("srgbClr", A);
                                    if (clr.Count > 0)
                                        shape.Line = Theme.FromHex(((XmlElement)clr[0]).GetAttribute("val"), Color.Transparent);
                                }
                            }
                        }
                    }
                }

                var tx = el.GetElementsByTagName("txBody", P);
                if (tx.Count > 0)
                {
                    var lines = new List<string>();
                    foreach (XmlNode pn in tx[0].ChildNodes)
                    {
                        if (!(pn is XmlElement) || pn.LocalName != "p") continue;
                        var sb = new StringBuilder();
                        foreach (XmlElement tn in ((XmlElement)pn).GetElementsByTagName("t", A))
                            sb.Append(tn.InnerText);
                        lines.Add(sb.ToString());
                    }
                    shape.Text = string.Join("\n", lines.ToArray());

                    var para = ((XmlElement)tx[0]).GetElementsByTagName("p", A);
                    if (para.Count > 0)
                    {
                        string algn = ((XmlElement)para[0]).GetAttribute("algn");
                        if (algn == "ctr") shape.Align = ShAlign.Center;
                        else if (algn == "r") shape.Align = ShAlign.Right;
                    }

                    var rPr = ((XmlElement)tx[0]).GetElementsByTagName("rPr", A);
                    if (rPr.Count > 0)
                    {
                        var rr = (XmlElement)rPr[0];
                        int sz;
                        if (int.TryParse(rr.GetAttribute("sz"), out sz)) shape.FontSize = sz / 75f;
                        shape.Bold = rr.GetAttribute("b") == "1";
                        shape.Italic = rr.GetAttribute("i") == "1";
                        var colors = rr.GetElementsByTagName("srgbClr", A);
                        if (colors.Count > 0)
                            shape.Color = Theme.FromHex(((XmlElement)colors[0]).GetAttribute("val"), Color.Black);
                    }
                    if (shape.Text.Length == 0 && shape.Kind == ShKind.Text) shape.Kind = ShKind.Text;
                }
                else
                {
                    shape.Text = "";
                }

                if (shape.Kind == ShKind.Text && !txBox && shape.Text.Length == 0 && solidIndex < 0 && shape.Fill == Color.Transparent)
                    continue;

                var ph = el.GetElementsByTagName("ph", P);
                if (ph.Count > 0)
                {
                    string t = ((XmlElement)ph[0]).GetAttribute("type");
                    shape.Placeholder = t == "ftr" ? "footer" : t == "sldNum" ? "slideNumber" : t == "body" ? "body" : t == "title" ? "title" : "";
                }

                page.Elements.Add(shape);
            }
        }

        private class ImageBlob
        {
            public byte[] Data;
            public string Ext;
        }

        private static string ExtFromPart(PackagePart part)
        {
            string ct = "";
            try { ct = part.ContentType ?? ""; } catch { }
            if (ct.EndsWith("jpeg", StringComparison.OrdinalIgnoreCase) || ct.EndsWith("jpg", StringComparison.OrdinalIgnoreCase)) return "jpg";
            if (ct.EndsWith("gif", StringComparison.OrdinalIgnoreCase)) return "gif";
            if (ct.EndsWith("bmp", StringComparison.OrdinalIgnoreCase)) return "bmp";
            if (ct.EndsWith("tiff", StringComparison.OrdinalIgnoreCase)) return "tif";
            return "png";
        }

        private static void ReadPicture(XmlElement el, SlidePage page, Dictionary<string, ImageBlob> images)
        {
            var shape = new ShEle { Kind = ShKind.Image, ImageName = "图片" };
            var xfrm = el.GetElementsByTagName("xfrm", A);
            if (xfrm.Count > 0)
            {
                var off = ((XmlElement)xfrm[0]).GetElementsByTagName("off", A);
                var ext = ((XmlElement)xfrm[0]).GetElementsByTagName("ext", A);
                if (off.Count > 0)
                {
                    shape.X = ParseEmu(((XmlElement)off[0]).GetAttribute("x"));
                    shape.Y = ParseEmu(((XmlElement)off[0]).GetAttribute("y"));
                }
                if (ext.Count > 0)
                {
                    shape.W = ParseEmu(((XmlElement)ext[0]).GetAttribute("cx"));
                    shape.H = ParseEmu(((XmlElement)ext[0]).GetAttribute("cy"));
                }
                shape.FlipH = ((XmlElement)xfrm[0]).GetAttribute("flipH") == "1";
                shape.FlipV = ((XmlElement)xfrm[0]).GetAttribute("flipV") == "1";
            }

            var cnv = el.GetElementsByTagName("cNvPr", P);
            if (cnv.Count > 0)
            {
                string name = ((XmlElement)cnv[0]).GetAttribute("name");
                string descr = ((XmlElement)cnv[0]).GetAttribute("descr");
                if (!string.IsNullOrEmpty(descr)) shape.ImageName = descr;
                else if (!string.IsNullOrEmpty(name)) shape.ImageName = name;
            }

            var blips = el.GetElementsByTagName("blip", A);
            if (blips.Count > 0)
            {
                string rid = null;
                foreach (XmlAttribute at in ((XmlElement)blips[0]).Attributes)
                    if (at.LocalName == "embed" && at.NamespaceURI == R) rid = at.Value;
                ImageBlob blob;
                if (rid != null && images != null && images.TryGetValue(rid, out blob) && blob.Data != null)
                {
                    shape.ImageData = blob.Data;
                    shape.ImageExt = blob.Ext;
                }
            }
            var src = el.GetElementsByTagName("srcRect", A);
            if (src.Count > 0)
            {
                var sr = (XmlElement)src[0];
                shape.CropLeft = CropFromXml(sr.GetAttribute("l"));
                shape.CropTop = CropFromXml(sr.GetAttribute("t"));
                shape.CropRight = CropFromXml(sr.GetAttribute("r"));
                shape.CropBottom = CropFromXml(sr.GetAttribute("b"));
            }

            var alpha = el.GetElementsByTagName("alphaModFix", A);
            if (alpha.Count > 0)
            {
                int amt;
                if (int.TryParse(((XmlElement)alpha[0]).GetAttribute("amt"), out amt))
                    shape.Transparency = Math.Max(0, Math.Min(100, 100 - amt / 1000));
            }
            shape.Grayscale = el.GetElementsByTagName("grayscl", A).Count > 0;
            var lum = el.GetElementsByTagName("lum", A);
            if (lum.Count > 0)
            {
                int bright, contrast;
                if (int.TryParse(((XmlElement)lum[0]).GetAttribute("bright"), out bright))
                    shape.Brightness = Math.Max(-100, Math.Min(100, bright / 1000));
                if (int.TryParse(((XmlElement)lum[0]).GetAttribute("contrast"), out contrast))
                    shape.Contrast = Math.Max(-100, Math.Min(100, contrast / 1000));
            }
            var lns = el.GetElementsByTagName("ln", A);
            if (lns.Count > 0)
            {
                var ln = (XmlElement)lns[0];
                float emu;
                if (float.TryParse(ln.GetAttribute("w"), NumberStyles.Any, CultureInfo.InvariantCulture, out emu))
                    shape.BorderWidth = Math.Max(0, Math.Min(12, (int)Math.Round(emu / 12700f)));
                var fills = ln.GetElementsByTagName("srgbClr", A);
                if (fills.Count > 0)
                    shape.BorderColor = Theme.FromHex(((XmlElement)fills[0]).GetAttribute("val"), Color.White);
            }
            shape.Shadow = el.GetElementsByTagName("outerShdw", A).Count > 0;
            page.Elements.Add(shape);
        }

        private static float CropFromXml(string s)
        {
            float v;
            if (!float.TryParse(s, out v)) return 0f;
            v = v / 100000f;
            if (v < 0f) return 0f;
            return v > 0.48f ? 0.48f : v;
        }

        private static float ParseEmu(string s)
        {
            float f;
            if (float.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out f)) return f / EmuPerUnit;
            return 0;
        }
    }
}

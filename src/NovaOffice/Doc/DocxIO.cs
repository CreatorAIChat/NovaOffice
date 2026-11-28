using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Text;
using System.Xml;
using NovaOffice.Core;

namespace NovaOffice.Doc
{
    /// <summary>最小但合规的 WordprocessingML 读写（DOCX）。</summary>
    public static class DocxIO
    {
        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string MainType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        private const string NumType = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
        private const string OfficeDocRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
        private const string NumberingRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
        private const string HeaderRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
        private const string FooterRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
        private const string HeaderType = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
        private const string FooterType = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
        private const string CommentsType = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
        private const string CommentsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
        private const string StylesRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
        private const string StylesType = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
        private const string ImageRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
        private const string WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";

        public static void Save(DocModel model, string path)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                Save(model, fs);
        }

        public static byte[] ToBytes(DocModel model)
        {
            using (var ms = new MemoryStream())
            {
                Save(model, ms);
                return ms.ToArray();
            }
        }

        public static DocModel FromBytes(byte[] bytes)
        {
            using (var ms = new MemoryStream(bytes))
                return Load(ms);
        }

        public static void Save(DocModel model, Stream stream)
        {
            using (var pkg = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
            {
                try { pkg.PackageProperties.Title = model.Title ?? ""; } catch { }
                try { pkg.PackageProperties.Creator = "NOVA Office"; } catch { }

                var docPart = pkg.CreatePart(new Uri("/word/document.xml", UriKind.Relative), MainType);
                pkg.CreateRelationship(new Uri("word/document.xml", UriKind.Relative), TargetMode.Internal, OfficeDocRel);

                model.Normalize();
                int sectionCount = model.Sections.Count;
                string[] headerRelIds = new string[sectionCount];
                string[] footerRelIds = new string[sectionCount];
                for (int si = 0; si < sectionCount; si++)
                {
                    var sec = model.Sections[si];
                    if (!string.IsNullOrWhiteSpace(sec.HeaderText))
                    {
                        string name = "header" + (si + 1) + ".xml";
                        var headerPart = pkg.CreatePart(new Uri("/word/" + name, UriKind.Relative), HeaderType);
                        headerRelIds[si] = docPart.CreateRelationship(new Uri(name, UriKind.Relative), TargetMode.Internal, HeaderRel).Id;
                        WritePageChromePart(headerPart, sec.HeaderText, false, false);
                    }
                    if (!string.IsNullOrWhiteSpace(sec.FooterText) || sec.PageNumbers)
                    {
                        string name = "footer" + (si + 1) + ".xml";
                        var footerPart = pkg.CreatePart(new Uri("/word/" + name, UriKind.Relative), FooterType);
                        footerRelIds[si] = docPart.CreateRelationship(new Uri(name, UriKind.Relative), TargetMode.Internal, FooterRel).Id;
                        WritePageChromePart(footerPart, sec.FooterText, sec.PageNumbers, true);
                    }
                }

                var stylesPart = pkg.CreatePart(new Uri("/word/styles.xml", UriKind.Relative), StylesType);
                docPart.CreateRelationship(new Uri("styles.xml", UriKind.Relative), TargetMode.Internal, StylesRel);
                WriteStyles(stylesPart, model.Styles);

                bool needNumbering = false;
                foreach (var p in model.Paras) if (p.Bullet) { needNumbering = true; break; }

                if (needNumbering)
                {
                    var numPart = pkg.CreatePart(new Uri("/word/numbering.xml", UriKind.Relative), NumType);
                    docPart.CreateRelationship(new Uri("numbering.xml", UriKind.Relative), TargetMode.Internal, NumberingRel);
                    WriteNumbering(numPart);
                }

                if (model.Comments.Count > 0)
                {
                    var commentsPart = pkg.CreatePart(new Uri("/word/comments.xml", UriKind.Relative), CommentsType);
                    docPart.CreateRelationship(new Uri("comments.xml", UriKind.Relative), TargetMode.Internal, CommentsRel);
                    WriteComments(commentsPart, model.Comments);
                }

                var imageRels = new Dictionary<int, string>();
                int imageNo = 1;
                for (int pi = 0; pi < model.Paras.Count; pi++)
                {
                    var img = model.Paras[pi].Image;
                    if (img == null || img.Data == null || img.Data.Length == 0) continue;
                    string ext = (img.Ext ?? "png").ToLowerInvariant();
                    if (ext == "jpeg") ext = "jpg";
                    string mime = ext == "jpg" ? "image/jpeg" : (ext == "gif" ? "image/gif" : (ext == "bmp" ? "image/bmp" : "image/png"));
                    string name = "image" + imageNo + "." + ext;
                    var part = pkg.CreatePart(new Uri("/word/media/" + name, UriKind.Relative), mime);
                    using (var ms = new MemoryStream(img.Data))
                    using (var ps = part.GetStream(FileMode.Create, FileAccess.Write))
                        ms.CopyTo(ps);
                    var rel = docPart.CreateRelationship(new Uri("media/" + name, UriKind.Relative), TargetMode.Internal, ImageRel);
                    imageRels[pi] = rel.Id;
                    imageNo++;
                }

                var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false };
                using (var s = docPart.GetStream(FileMode.Create, FileAccess.Write))
                using (var xw = XmlWriter.Create(s, settings))
                {
                    xw.WriteStartDocument(true);
                    xw.WriteStartElement("w", "document", W);
                    xw.WriteStartElement("w", "body", W);

                    int curSec = 0;
                    for (int pi = 0; pi < model.Paras.Count; pi++)
                    {
                        var p = model.Paras[pi];
                        if (p.Table != null) WriteTable(xw, p.Table);
                        else WriteParagraph(model, xw, p, model.Comments, pi, imageRels.ContainsKey(pi) ? imageRels[pi] : null,
                            p.SectionBreak ? model.Sections[Math.Min(curSec, sectionCount - 1)] : null,
                            p.SectionBreak ? headerRelIds[Math.Min(curSec, sectionCount - 1)] : null,
                            p.SectionBreak ? footerRelIds[Math.Min(curSec, sectionCount - 1)] : null);
                        if (p.SectionBreak) curSec++;
                    }
                    if (model.Paras.Count > 0 && model.Paras[model.Paras.Count - 1].Table != null)
                    {
                        var tail = new DPara();
                        tail.Runs.Add(new DRun());
                        WriteParagraph(model, xw, tail);
                    }

                    WriteSectPr(xw, model.Sections[sectionCount - 1],
                        headerRelIds[sectionCount - 1], footerRelIds[sectionCount - 1]);

                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteEndDocument();
                }
            }
        }

        private static void WriteSectPr(XmlWriter xw, DocSection sec, string headerRelId, string footerRelId)
        {
            xw.WriteStartElement("w", "sectPr", W);
            if (headerRelId != null)
            {
                xw.WriteStartElement("w", "headerReference", W);
                xw.WriteAttributeString("w", "type", W, "default");
                xw.WriteAttributeString("r", "id", R, headerRelId);
                xw.WriteEndElement();
            }
            if (footerRelId != null)
            {
                xw.WriteStartElement("w", "footerReference", W);
                xw.WriteAttributeString("w", "type", W, "default");
                xw.WriteAttributeString("r", "id", R, footerRelId);
                xw.WriteEndElement();
            }
            xw.WriteStartElement("w", "pgSz", W);
            xw.WriteAttributeString("w", "w", W, sec != null && sec.Landscape ? "16838" : "11906");
            xw.WriteAttributeString("w", "h", W, sec != null && sec.Landscape ? "11906" : "16838");
            if (sec != null && sec.Landscape) xw.WriteAttributeString("w", "orient", W, "landscape");
            xw.WriteEndElement();
            xw.WriteStartElement("w", "pgMar", W);
            xw.WriteAttributeString("w", "top", W, "1440");
            xw.WriteAttributeString("w", "right", W, "1440");
            xw.WriteAttributeString("w", "bottom", W, "1440");
            xw.WriteAttributeString("w", "left", W, "1440");
            xw.WriteAttributeString("w", "header", W, "720");
            xw.WriteAttributeString("w", "footer", W, "720");
            xw.WriteAttributeString("w", "gutter", W, "0");
            xw.WriteEndElement();
            xw.WriteEndElement();
        }

        private static void WriteStyles(PackagePart part, List<DocStyle> styles)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var xw = XmlWriter.Create(s, settings))
            {
                xw.WriteStartDocument(true);
                xw.WriteStartElement("w", "styles", W);
                xw.WriteStartElement("w", "docDefaults", W);
                xw.WriteStartElement("w", "rPrDefault", W);
                xw.WriteStartElement("w", "rPr", W);
                xw.WriteStartElement("w", "rFonts", W);
                xw.WriteAttributeString("w", "ascii", W, Theme.UiFamily);
                xw.WriteAttributeString("w", "eastAsia", W, Theme.UiFamily);
                xw.WriteEndElement();
                xw.WriteStartElement("w", "sz", W); xw.WriteAttributeString("w", "val", W, "22"); xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndElement();

                foreach (var st in styles)
                {
                    xw.WriteStartElement("w", "style", W);
                    xw.WriteAttributeString("w", "type", W, "paragraph");
                    xw.WriteAttributeString("w", "styleId", W, st.Id);
                    xw.WriteStartElement("w", "name", W); xw.WriteAttributeString("w", "val", W, st.Name); xw.WriteEndElement();
                    if (st.Id != "NOVA1")
                    {
                        xw.WriteStartElement("w", "basedOn", W); xw.WriteAttributeString("w", "val", W, "NOVA1"); xw.WriteEndElement();
                    }
                    xw.WriteStartElement("w", "qFormat", W); xw.WriteEndElement();
                    xw.WriteStartElement("w", "pPr", W);
                    xw.WriteStartElement("w", "spacing", W);
                    xw.WriteAttributeString("w", "after", W, ((int)Math.Round(st.SpaceAfter * 20)).ToString());
                    xw.WriteEndElement();
                    xw.WriteStartElement("w", "jc", W);
                    xw.WriteAttributeString("w", "val", W, st.Align == HAlign.Center ? "center" : (st.Align == HAlign.Right ? "right" : (st.Align == HAlign.Justify ? "both" : "left")));
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteStartElement("w", "rPr", W);
                    xw.WriteStartElement("w", "rFonts", W);
                    xw.WriteAttributeString("w", "ascii", W, st.Font);
                    xw.WriteAttributeString("w", "hAnsi", W, st.Font);
                    xw.WriteAttributeString("w", "eastAsia", W, st.Font);
                    xw.WriteEndElement();
                    if (st.Bold) { xw.WriteStartElement("w", "b", W); xw.WriteEndElement(); }
                    if (st.Italic) { xw.WriteStartElement("w", "i", W); xw.WriteEndElement(); }
                    xw.WriteStartElement("w", "color", W); xw.WriteAttributeString("w", "val", W, Theme.Hex(st.Color)); xw.WriteEndElement();
                    xw.WriteStartElement("w", "sz", W); xw.WriteAttributeString("w", "val", W, ((int)Math.Round(st.Size * 2)).ToString()); xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                }
                xw.WriteEndElement();
                xw.WriteEndDocument();
            }
        }

        private static void WritePageChromePart(PackagePart part, string text, bool pageNumbers, bool isFooter)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var xw = XmlWriter.Create(s, settings))
            {
                xw.WriteStartDocument(true);
                xw.WriteStartElement("w", isFooter ? "ftr" : "hdr", W);
                xw.WriteStartElement("w", "p", W);
                bool hasToken = WriteChromeRich(xw, text);
                if (pageNumbers && !hasToken)
                {
                    if (!string.IsNullOrEmpty(text)) WriteChromeRun(xw, "   ");
                    WriteChromeRun(xw, "第 ");
                    WriteField(xw, " PAGE ", "1");
                    WriteChromeRun(xw, " / ");
                    WriteField(xw, " NUMPAGES ", "1");
                    WriteChromeRun(xw, " 页");
                }
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndDocument();
            }
        }

        /// <summary>写入含 {page}/{pages} 占位符的页眉或页脚，占位符转成 Word 域。</summary>
        private static bool WriteChromeRich(XmlWriter xw, string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            bool hasToken = false;
            int pos = 0;
            while (pos < text.Length)
            {
                int next = -1;
                string token = null;
                string[] tokens = { "{page}", "{pages}", "{页码}", "{总页数}" };
                for (int i = 0; i < tokens.Length; i++)
                {
                    int at = text.IndexOf(tokens[i], pos, StringComparison.OrdinalIgnoreCase);
                    if (at >= 0 && (next < 0 || at < next))
                    {
                        next = at;
                        token = tokens[i];
                    }
                }
                if (next < 0)
                {
                    WriteChromeRun(xw, text.Substring(pos));
                    break;
                }
                if (next > pos) WriteChromeRun(xw, text.Substring(pos, next - pos));
                if (token == "{pages}" || token == "{总页数}")
                    WriteField(xw, " NUMPAGES ", "1");
                else
                    WriteField(xw, " PAGE ", "1");
                hasToken = true;
                pos = next + token.Length;
            }
            return hasToken;
        }

        private static void WriteChromeRun(XmlWriter xw, string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            xw.WriteStartElement("w", "r", W);
            xw.WriteStartElement("w", "rPr", W);
            xw.WriteStartElement("w", "color", W);
            xw.WriteAttributeString("w", "val", W, "7D8492");
            xw.WriteEndElement();
            xw.WriteStartElement("w", "sz", W);
            xw.WriteAttributeString("w", "val", W, "18");
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteStartElement("w", "t", W);
            xw.WriteAttributeString("xml", "space", null, "preserve");
            xw.WriteString(text);
            xw.WriteEndElement();
            xw.WriteEndElement();
        }

        private static void WriteField(XmlWriter xw, string instruction, string placeholder)
        {
            xw.WriteStartElement("w", "fldSimple", W);
            xw.WriteAttributeString("w", "instr", W, instruction);
            xw.WriteStartElement("w", "r", W);
            xw.WriteStartElement("w", "t", W);
            xw.WriteString(placeholder);
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
        }

        private static void WriteNumbering(PackagePart part)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var xw = XmlWriter.Create(s, settings))
            {
                xw.WriteStartDocument(true);
                xw.WriteStartElement("w", "numbering", W);
                xw.WriteStartElement("w", "abstractNum", W);
                xw.WriteAttributeString("w", "abstractNumId", W, "0");
                xw.WriteStartElement("w", "multiLevelType", W);
                xw.WriteAttributeString("w", "val", W, "hybridMultilevel");
                xw.WriteEndElement();
                xw.WriteStartElement("w", "lvl", W);
                xw.WriteAttributeString("w", "ilvl", W, "0");
                xw.WriteStartElement("w", "start", W); xw.WriteAttributeString("w", "val", W, "1"); xw.WriteEndElement();
                xw.WriteStartElement("w", "numFmt", W); xw.WriteAttributeString("w", "val", W, "bullet"); xw.WriteEndElement();
                xw.WriteStartElement("w", "lvlText", W); xw.WriteAttributeString("w", "val", W, "•"); xw.WriteEndElement();
                xw.WriteStartElement("w", "lvlJc", W); xw.WriteAttributeString("w", "val", W, "left"); xw.WriteEndElement();
                xw.WriteStartElement("w", "pPr", W);
                xw.WriteStartElement("w", "ind", W);
                xw.WriteAttributeString("w", "left", W, "720");
                xw.WriteAttributeString("w", "hanging", W, "360");
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteStartElement("w", "rPr", W);
                xw.WriteStartElement("w", "rFonts", W);
                xw.WriteAttributeString("w", "ascii", W, "Symbol");
                xw.WriteAttributeString("w", "hAnsi", W, "Symbol");
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteStartElement("w", "num", W);
                xw.WriteAttributeString("w", "numId", W, "1");
                xw.WriteStartElement("w", "abstractNumId", W);
                xw.WriteAttributeString("w", "val", W, "0");
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndElement();
                xw.WriteEndDocument();
            }
        }

        private static void WriteTable(XmlWriter xw, DTable t)
        {
            xw.WriteStartElement("w", "tbl", W);
            xw.WriteStartElement("w", "tblPr", W);
            xw.WriteStartElement("w", "tblW", W);
            xw.WriteAttributeString("w", "w", W, "0");
            xw.WriteAttributeString("w", "type", W, "auto");
            xw.WriteEndElement();
            xw.WriteStartElement("w", "tblBorders", W);
            foreach (string side in new[] { "top", "left", "bottom", "right", "insideH", "insideV" })
            {
                xw.WriteStartElement("w", side, W);
                xw.WriteAttributeString("w", "val", W, "single");
                xw.WriteAttributeString("w", "sz", W, "6");
                xw.WriteAttributeString("w", "space", W, "0");
                xw.WriteAttributeString("w", "color", W, "B7BEC8");
                xw.WriteEndElement();
            }
            xw.WriteEndElement();
            xw.WriteStartElement("w", "tblLayout", W);
            xw.WriteAttributeString("w", "type", W, "autofit");
            xw.WriteEndElement();
            xw.WriteEndElement();

            int cellW = t.Cols <= 0 ? 4500 : 9026 / t.Cols;
            xw.WriteStartElement("w", "tblGrid", W);
            for (int c = 0; c < t.Cols; c++)
            {
                xw.WriteStartElement("w", "gridCol", W);
                xw.WriteAttributeString("w", "w", W, cellW.ToString());
                xw.WriteEndElement();
            }
            xw.WriteEndElement();

            for (int r = 0; r < t.Rows; r++)
            {
                xw.WriteStartElement("w", "tr", W);
                xw.WriteStartElement("w", "trPr", W);
                xw.WriteStartElement("w", "trHeight", W);
                xw.WriteAttributeString("w", "val", W, r == 0 ? "560" : "520");
                xw.WriteAttributeString("w", "hRule", W, "atLeast");
                xw.WriteEndElement();
                xw.WriteEndElement();

                for (int c = 0; c < t.Cols; c++)
                {
                    xw.WriteStartElement("w", "tc", W);
                    xw.WriteStartElement("w", "tcPr", W);
                    xw.WriteStartElement("w", "tcW", W);
                    xw.WriteAttributeString("w", "w", W, cellW.ToString());
                    xw.WriteAttributeString("w", "type", W, "dxa");
                    xw.WriteEndElement();
                    if (r == 0)
                    {
                        xw.WriteStartElement("w", "shd", W);
                        xw.WriteAttributeString("w", "val", W, "clear");
                        xw.WriteAttributeString("w", "color", W, "auto");
                        xw.WriteAttributeString("w", "fill", W, "EEF2F6");
                        xw.WriteEndElement();
                    }
                    xw.WriteEndElement();

                    xw.WriteStartElement("w", "p", W);
                    xw.WriteStartElement("w", "pPr", W);
                    xw.WriteStartElement("w", "spacing", W);
                    xw.WriteAttributeString("w", "before", W, "0");
                    xw.WriteAttributeString("w", "after", W, "0");
                    xw.WriteAttributeString("w", "line", W, "240");
                    xw.WriteAttributeString("w", "lineRule", W, "auto");
                    xw.WriteEndElement();
                    xw.WriteEndElement();

                    xw.WriteStartElement("w", "r", W);
                    xw.WriteStartElement("w", "rPr", W);
                    xw.WriteStartElement("w", "rFonts", W);
                    xw.WriteAttributeString("w", "ascii", W, "Microsoft YaHei");
                    xw.WriteAttributeString("w", "hAnsi", W, "Microsoft YaHei");
                    xw.WriteAttributeString("w", "eastAsia", W, "Microsoft YaHei");
                    xw.WriteEndElement();
                    if (r == 0) { xw.WriteStartElement("w", "b", W); xw.WriteEndElement(); }
                    xw.WriteStartElement("w", "sz", W);
                    xw.WriteAttributeString("w", "val", W, "21");
                    xw.WriteEndElement();
                    xw.WriteEndElement();

                    xw.WriteStartElement("w", "t", W);
                    xw.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    xw.WriteString(t.Get(r, c));
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                }
                xw.WriteEndElement();
            }
            xw.WriteEndElement();
        }

        private static DTable ReadTable(XmlElement tblEl)
        {
            var rows = new List<List<string>>();
            foreach (XmlNode rn in tblEl.ChildNodes)
            {
                if (!(rn is XmlElement) || rn.LocalName != "tr") continue;
                var cells = new List<string>();
                foreach (XmlNode cn in rn.ChildNodes)
                {
                    if (!(cn is XmlElement) || cn.LocalName != "tc") continue;
                    var sb = new StringBuilder();
                    var texts = ((XmlElement)cn).GetElementsByTagName("t", W);
                    foreach (XmlNode tn in texts)
                        if (tn is XmlElement) sb.Append(tn.InnerText);
                    cells.Add(sb.ToString());
                }
                if (cells.Count > 0) rows.Add(cells);
            }
            if (rows.Count == 0) return null;
            int cols = 0;
            foreach (var row in rows) cols = Math.Max(cols, row.Count);
            if (cols == 0) return null;
            var t = new DTable(rows.Count, cols);
            for (int r = 0; r < rows.Count; r++)
                for (int c = 0; c < rows[r].Count; c++)
                    t.Set(r, c, rows[r][c]);
            return t;
        }

        private static void WriteComments(PackagePart part, List<DComment> comments)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var xw = XmlWriter.Create(s, settings))
            {
                xw.WriteStartDocument(true);
                xw.WriteStartElement("w", "comments", W);
                foreach (var c in comments)
                {
                    xw.WriteStartElement("w", "comment", W);
                    xw.WriteAttributeString("w", "id", W, c.Id.ToString());
                    xw.WriteAttributeString("w", "author", W, string.IsNullOrEmpty(c.Author) ? "NOVA" : c.Author);
                    xw.WriteAttributeString("w", "initials", W, "NV");
                    xw.WriteAttributeString("w", "date", W, c.Date.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
                    xw.WriteStartElement("w", "p", W);
                    xw.WriteStartElement("w", "r", W);
                    xw.WriteStartElement("w", "t", W);
                    xw.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    xw.WriteString(c.Text ?? "");
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                }
                xw.WriteEndElement();
                xw.WriteEndDocument();
            }
        }

        private static void WriteImageRun(XmlWriter xw, DImage img, string relId)
        {
            int cx = 600 * 9525;
            int cy = (int)Math.Round(600.0 * Math.Max(1, img.PixelH) / Math.Max(1, img.PixelW) * 9525);
            xw.WriteStartElement("w", "r", W);
            xw.WriteStartElement("w", "drawing", W);

            xw.WriteStartElement("wp", "inline", WP);
            xw.WriteStartElement("wp", "extent", WP);
            xw.WriteAttributeString("cx", cx.ToString());
            xw.WriteAttributeString("cy", cy.ToString());
            xw.WriteEndElement();
            xw.WriteStartElement("wp", "docPr", WP);
            xw.WriteAttributeString("id", "1");
            xw.WriteAttributeString("name", "NOVA Image");
            xw.WriteEndElement();

            xw.WriteStartElement("a", "graphic", A);
            xw.WriteStartElement("a", "graphicData", A);
            xw.WriteAttributeString("uri", PIC);
            xw.WriteStartElement("pic", "pic", PIC);
            xw.WriteStartElement("pic", "nvPicPr", PIC);
            xw.WriteStartElement("pic", "cNvPr", PIC);
            xw.WriteAttributeString("id", "1");
            xw.WriteAttributeString("name", "image." + (img.Ext ?? "png"));
            xw.WriteEndElement();
            xw.WriteStartElement("pic", "cNvPicPr", PIC);
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteStartElement("pic", "blipFill", PIC);
            xw.WriteStartElement("a", "blip", A);
            xw.WriteAttributeString("r", "embed", R, relId);
            xw.WriteEndElement();
            xw.WriteStartElement("a", "stretch", A);
            xw.WriteStartElement("a", "fillRect", A);
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteStartElement("pic", "spPr", PIC);
            xw.WriteStartElement("a", "xfrm", A);
            xw.WriteStartElement("a", "off", A);
            xw.WriteAttributeString("x", "0"); xw.WriteAttributeString("y", "0");
            xw.WriteEndElement();
            xw.WriteStartElement("a", "ext", A);
            xw.WriteAttributeString("cx", cx.ToString()); xw.WriteAttributeString("cy", cy.ToString());
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteStartElement("a", "prstGeom", A);
            xw.WriteAttributeString("prst", "rect");
            xw.WriteStartElement("a", "avLst", A);
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
            xw.WriteEndElement();
        }

        private static void WriteParagraph(DocModel model, XmlWriter xw, DPara p, List<DComment> comments = null, int pIndex = -1, string imageRelId = null,
            DocSection section = null, string headerRelId = null, string footerRelId = null)
        {
            xw.WriteStartElement("w", "p", W);
            xw.WriteStartElement("w", "pPr", W);

            if (!string.IsNullOrEmpty(p.StyleName))
            {
                var st = model.StyleByName(p.StyleName);
                xw.WriteStartElement("w", "pStyle", W);
                xw.WriteAttributeString("w", "val", W, st == null ? "NOVA1" : st.Id);
                xw.WriteEndElement();
            }

            if (p.Bullet)
            {
                xw.WriteStartElement("w", "numPr", W);
                xw.WriteStartElement("w", "ilvl", W); xw.WriteAttributeString("w", "val", W, "0"); xw.WriteEndElement();
                xw.WriteStartElement("w", "numId", W); xw.WriteAttributeString("w", "val", W, "1"); xw.WriteEndElement();
                xw.WriteEndElement();
            }

            if (p.PageBreakBefore)
            {
                xw.WriteStartElement("w", "pageBreakBefore", W);
                xw.WriteEndElement();
            }

            int after = (int)Math.Round(p.SpaceAfter * 20);
            xw.WriteStartElement("w", "spacing", W);
            xw.WriteAttributeString("w", "after", W, after.ToString());
            xw.WriteAttributeString("w", "line", W, "276");
            xw.WriteAttributeString("w", "lineRule", W, "auto");
            xw.WriteEndElement();

            string jc = p.Align == HAlign.Center ? "center" : (p.Align == HAlign.Right ? "right" : (p.Align == HAlign.Justify ? "both" : "left"));
            xw.WriteStartElement("w", "jc", W);
            xw.WriteAttributeString("w", "val", W, jc);
            xw.WriteEndElement();

            if (section != null) WriteSectPr(xw, section, headerRelId, footerRelId);
            xw.WriteEndElement();

            if (comments != null && pIndex >= 0)
            {
                foreach (var c in comments)
                {
                    if (c.P1 != pIndex) continue;
                    xw.WriteStartElement("w", "commentRangeStart", W);
                    xw.WriteAttributeString("w", "id", W, c.Id.ToString());
                    xw.WriteEndElement();
                }
            }

            if (imageRelId != null && p.Image != null)
                WriteImageRun(xw, p.Image, imageRelId);

            if (p.Runs.Count == 0 && imageRelId == null)
            {
                xw.WriteStartElement("w", "r", W);
                xw.WriteStartElement("w", "t", W);
                xw.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                xw.WriteString("");
                xw.WriteEndElement();
                xw.WriteEndElement();
            }
            else
            {
                int runOrd = 0;
                foreach (var r in p.Runs)
                {
                    string revTag = r.Revision == RevisionKind.Insert ? "ins" : (r.Revision == RevisionKind.Delete ? "del" : null);
                    if (revTag != null)
                    {
                        xw.WriteStartElement("w", revTag, W);
                        xw.WriteAttributeString("w", "id", W, ((Math.Max(0, pIndex) + 1) * 1000 + (runOrd++)).ToString());
                        xw.WriteAttributeString("w", "author", W, "NOVA");
                        xw.WriteAttributeString("w", "date", W, DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
                    }
                    xw.WriteStartElement("w", "r", W);
                    xw.WriteStartElement("w", "rPr", W);

                    xw.WriteStartElement("w", "rFonts", W);
                    xw.WriteAttributeString("w", "ascii", W, r.Font);
                    xw.WriteAttributeString("w", "hAnsi", W, r.Font);
                    xw.WriteAttributeString("w", "eastAsia", W, r.Font);
                    xw.WriteEndElement();

                    if (r.Bold) { xw.WriteStartElement("w", "b", W); xw.WriteEndElement(); }
                    if (r.Italic) { xw.WriteStartElement("w", "i", W); xw.WriteEndElement(); }
                    if (r.Strike) { xw.WriteStartElement("w", "strike", W); xw.WriteEndElement(); }

                    xw.WriteStartElement("w", "color", W);
                    xw.WriteAttributeString("w", "val", W, Theme.Hex(r.Color));
                    xw.WriteEndElement();

                    xw.WriteStartElement("w", "sz", W);
                    xw.WriteAttributeString("w", "val", W, ((int)Math.Round(r.Size * 2)).ToString());
                    xw.WriteEndElement();
                    xw.WriteStartElement("w", "szCs", W);
                    xw.WriteAttributeString("w", "val", W, ((int)Math.Round(r.Size * 2)).ToString());
                    xw.WriteEndElement();

                    if (r.Underline)
                    {
                        xw.WriteStartElement("w", "u", W);
                        xw.WriteAttributeString("w", "val", W, "single");
                        xw.WriteEndElement();
                    }
                    if (r.Highlight.A > 0)
                    {
                        xw.WriteStartElement("w", "shd", W);
                        xw.WriteAttributeString("w", "val", W, "clear");
                        xw.WriteAttributeString("w", "color", W, "auto");
                        xw.WriteAttributeString("w", "fill", W, Theme.Hex(r.Highlight));
                        xw.WriteEndElement();
                    }

                    xw.WriteEndElement();

                    xw.WriteStartElement("w", r.Revision == RevisionKind.Delete ? "delText" : "t", W);
                    xw.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    xw.WriteString(r.Text ?? "");
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                    if (revTag != null) xw.WriteEndElement();
                }
            }
            if (comments != null && pIndex >= 0)
            {
                foreach (var c in comments)
                {
                    if (c.P2 != pIndex) continue;
                    xw.WriteStartElement("w", "commentRangeEnd", W);
                    xw.WriteAttributeString("w", "id", W, c.Id.ToString());
                    xw.WriteEndElement();
                    xw.WriteStartElement("w", "r", W);
                    xw.WriteStartElement("w", "commentReference", W);
                    xw.WriteAttributeString("w", "id", W, c.Id.ToString());
                    xw.WriteEndElement();
                    xw.WriteEndElement();
                }
            }
            xw.WriteEndElement();
        }

        public static DocModel Load(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                return Load(fs, Path.GetFileNameWithoutExtension(path));
        }

        public static DocModel Load(Stream stream, string title = "未命名文档")
        {
            var model = new DocModel { Title = title };
            using (var pkg = Package.Open(stream, FileMode.Open, FileAccess.Read))
            {
                PackagePart main = null;
                try
                {
                    foreach (var rel in pkg.GetRelationshipsByType(OfficeDocRel))
                    {
                        main = pkg.GetPart(rel.TargetUri);
                        if (main != null) break;
                    }
                }
                catch { }
                if (main == null)
                {
                    try { main = pkg.GetPart(new Uri("/word/document.xml", UriKind.Relative)); } catch { }
                }
                if (main == null) throw new InvalidDataException("不是有效的 DOCX 文件：缺少主文档部件");

                var xdoc = new XmlDocument();
                using (var s = main.GetStream(FileMode.Open, FileAccess.Read))
                    xdoc.Load(s);

                XmlElement body = null;
                foreach (XmlNode n in xdoc.DocumentElement.ChildNodes)
                {
                    if (n is XmlElement && n.LocalName == "body") { body = (XmlElement)n; break; }
                }
                if (body == null) throw new InvalidDataException("DOCX 缺少 body");

                var stylesById = ReadStyles(pkg, main, model);
                model.Sections.Clear();
                var bodySectPr = Child(body, "sectPr");

                var commentStarts = new Dictionary<int, int>();
                var commentEnds = new Dictionary<int, int>();
                foreach (XmlNode node in body.ChildNodes)
                {
                    if (!(node is XmlElement)) continue;
                    var el = (XmlElement)node;
                    if (el.LocalName == "p")
                    {
                        foreach (XmlNode cn in el.GetElementsByTagName("commentRangeStart", W))
                        {
                            var ce = cn as XmlElement;
                            int id = 0;
                            if (ce != null) int.TryParse(Attr(ce, "id"), out id);
                            commentStarts[id] = model.Paras.Count;
                        }
                        foreach (XmlNode cn in el.GetElementsByTagName("commentRangeEnd", W))
                        {
                            var ce = cn as XmlElement;
                            int id = 0;
                            if (ce != null) int.TryParse(Attr(ce, "id"), out id);
                            commentEnds[id] = model.Paras.Count;
                        }
                        ReadParagraph(el, model, pkg, main, stylesById);
                        var pPr = Child(el, "pPr");
                        var paraSect = pPr == null ? null : Child(pPr, "sectPr");
                        if (paraSect != null)
                        {
                            model.Sections.Add(ReadSectPr(paraSect, pkg, main));
                            if (model.Paras.Count > 0) model.Paras[model.Paras.Count - 1].SectionBreak = true;
                        }
                    }
                    else if (el.LocalName == "tbl")
                    {
                        var table = ReadTable(el);
                        if (table != null)
                        {
                            var tp = new DPara { Table = table, SpaceAfter = 8f };
                            model.Paras.Add(tp);
                        }
                    }
                }

                if (model.Paras.Count == 0)
                {
                    var p = new DPara();
                    p.Runs.Add(new DRun());
                    model.Paras.Add(p);
                }
                if (bodySectPr != null) model.Sections.Add(ReadSectPr(bodySectPr, pkg, main));
                if (model.Sections.Count == 0) model.Sections.Add(new DocSection());
                ReadComments(pkg, main, model, commentStarts, commentEnds);
                model.Normalize();
            }
            return model;
        }

        private static void ReadComments(Package pkg, PackagePart main, DocModel model,
            Dictionary<int, int> starts, Dictionary<int, int> ends)
        {
            try
            {
                foreach (var rel in main.GetRelationshipsByType(CommentsRel))
                {
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(main.Uri, rel.TargetUri));
                    if (part == null) continue;
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                    foreach (XmlNode node in doc.GetElementsByTagName("comment", W))
                    {
                        var el = node as XmlElement;
                        if (el == null) continue;
                        int id = 0;
                        if (!int.TryParse(Attr(el, "id"), out id)) continue;
                        var sb = new StringBuilder();
                        foreach (XmlNode tn in el.GetElementsByTagName("t", W)) sb.Append(tn.InnerText);
                        var c = new DComment
                        {
                            Id = id,
                            Text = sb.ToString(),
                            Author = Attr(el, "author") ?? "NOVA",
                            P1 = starts.ContainsKey(id) ? starts[id] : 0,
                            P2 = ends.ContainsKey(id) ? ends[id] : (starts.ContainsKey(id) ? starts[id] : 0)
                        };
                        string date = Attr(el, "date");
                        DateTime dt;
                        if (!string.IsNullOrEmpty(date) && DateTime.TryParse(date, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out dt))
                            c.Date = dt;
                        model.Comments.Add(c);
                    }
                    break;
                }
            }
            catch { }
        }

        private static void ReadPageChrome(Package pkg, PackagePart main, DocModel model)
        {
            try
            {
                foreach (var rel in main.GetRelationshipsByType(HeaderRel))
                {
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(main.Uri, rel.TargetUri));
                    if (part == null) continue;
                    bool hasPage = false;
                    model.HeaderText = ReadChromeText(part, out hasPage, false);
                    break;
                }
            }
            catch { }
            try
            {
                foreach (var rel in main.GetRelationshipsByType(FooterRel))
                {
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(main.Uri, rel.TargetUri));
                    if (part == null) continue;
                    bool hasPage = false;
                    model.FooterText = ReadChromeText(part, out hasPage, true);
                    model.PageNumbers = hasPage;
                    break;
                }
            }
            catch { }
        }

        private static string ReadChromeText(PackagePart part, out bool hasPageField, bool stripAutoPageText)
        {
            hasPageField = false;
            var doc = new XmlDocument();
            using (var s = part.GetStream(FileMode.Open, FileAccess.Read))
                doc.Load(s);
            var sb = new StringBuilder();
            var nodes = doc.GetElementsByTagName("p", W);
            for (int pi = 0; pi < nodes.Count; pi++)
            {
                if (pi > 0) sb.Append('\n');
                var p = (XmlElement)nodes[pi];
                foreach (XmlNode node in p.ChildNodes)
                {
                    if (!(node is XmlElement)) continue;
                    var el = (XmlElement)node;
                    if (el.LocalName == "r")
                    {
                        string rt = TextOfRun(el);
                        if (rt.Length > 0) sb.Append(rt);
                    }
                    else if (el.LocalName == "fldSimple")
                    {
                        string instr = Attr(el, "instr");
                        if (instr.IndexOf("NUMPAGES", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            sb.Append("{pages}");
                            hasPageField = true;
                        }
                        else if (instr.IndexOf("PAGE", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            sb.Append("{page}");
                            hasPageField = true;
                        }
                    }
                }
            }
            string text = sb.ToString().Trim();
            if (stripAutoPageText && hasPageField)
            {
                // 读回时去掉“第 PAGE / NUMPAGES 页”自动页码文本，页码由 PageNumbers 单独绘制，避免重复。
                string[] suffixes = { "第 {page} / {pages} 页", "第 {page}/{pages} 页", "{page} / {pages}", "{page}/{pages}" };
                for (int i = 0; i < suffixes.Length; i++)
                {
                    if (text.EndsWith(suffixes[i], StringComparison.OrdinalIgnoreCase))
                    {
                        text = text.Substring(0, text.Length - suffixes[i].Length).TrimEnd();
                        break;
                    }
                }
            }
            return text;
        }

        private static string TextOfRun(XmlElement run)
        {
            var sb = new StringBuilder();
            foreach (XmlNode n in run.ChildNodes)
            {
                if (!(n is XmlElement)) continue;
                var el = (XmlElement)n;
                if (el.LocalName == "t") sb.Append(el.InnerText);
                else if (el.LocalName == "tab") sb.Append('\t');
            }
            return sb.ToString();
        }

        private static DImage ReadImage(XmlElement pEl, Package pkg, PackagePart main)
        {
            try
            {
                foreach (XmlNode dn in pEl.GetElementsByTagName("drawing", W))
                {
                    var de = dn as XmlElement;
                    if (de == null) continue;
                    var blips = de.GetElementsByTagName("blip", A);
                    if (blips.Count == 0) continue;
                    var blip = blips[0] as XmlElement;
                    if (blip == null) continue;
                    string id = Attr(blip, "embed");
                    if (string.IsNullOrEmpty(id)) continue;
                    var rel = main.GetRelationship(id);
                    if (rel == null) continue;
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(main.Uri, rel.TargetUri));
                    if (part == null) continue;
                    var img = new DImage();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read))
                    {
                        var ms = new MemoryStream();
                        s.CopyTo(ms);
                        img.Data = ms.ToArray();
                    }
                    string ext = part.Uri.ToString();
                    int dot = ext.LastIndexOf('.');
                    img.Ext = dot >= 0 ? ext.Substring(dot + 1).ToLowerInvariant() : "png";
                    var exts = de.GetElementsByTagName("extent", WP);
                    if (exts.Count > 0)
                    {
                        var ex = exts[0] as XmlElement;
                        long cx = 0, cy = 0;
                        if (ex != null)
                        {
                            long.TryParse(Attr(ex, "cx"), out cx);
                            long.TryParse(Attr(ex, "cy"), out cy);
                        }
                        img.PixelW = cx > 0 ? (int)(cx / 9525) : 600;
                        img.PixelH = cy > 0 ? (int)(cy / 9525) : 400;
                    }
                    try
                    {
                        using (var im = Image.FromStream(new MemoryStream(img.Data)))
                        {
                            if (img.PixelW <= 1) img.PixelW = im.Width;
                            if (img.PixelH <= 1) img.PixelH = im.Height;
                        }
                    }
                    catch { }
                    return img;
                }
            }
            catch { }
            return null;
        }

        private static DocSection ReadSectPr(XmlElement sectPr, Package pkg, PackagePart main)
        {
            var sec = new DocSection();
            var pgSz = Child(sectPr, "pgSz");
            if (pgSz != null)
            {
                string orient = Attr(pgSz, "orient");
                if (orient == "landscape") sec.Landscape = true;
                else
                {
                    int w = 0, h = 0;
                    int.TryParse(Attr(pgSz, "w"), out w);
                    int.TryParse(Attr(pgSz, "h"), out h);
                    if (w > h && w > 0) sec.Landscape = true;
                }
            }
            foreach (XmlNode n in sectPr.ChildNodes)
            {
                if (!(n is XmlElement)) continue;
                var el = (XmlElement)n;
                if (el.LocalName != "headerReference" && el.LocalName != "footerReference") continue;
                string relId = Attr(el, "id");
                if (string.IsNullOrEmpty(relId)) continue;
                string text = ReadChromeTextById(pkg, main, relId, out bool hasPage, el.LocalName == "footerReference");
                if (el.LocalName == "headerReference") sec.HeaderText = text;
                else
                {
                    sec.FooterText = text;
                    sec.PageNumbers = hasPage;
                }
            }
            return sec;
        }

        private static string ReadChromeTextById(Package pkg, PackagePart main, string relId, out bool hasPage, bool isFooter)
        {
            hasPage = false;
            try
            {
                foreach (var rel in main.GetRelationships())
                {
                    if (rel.Id != relId) continue;
                    var target = PackUriHelper.ResolvePartUri(main.Uri, rel.TargetUri);
                    var part = pkg.GetPart(target);
                    if (part == null) return "";
                    return ReadChromeText(part, out hasPage, isFooter);
                }
            }
            catch { }
            return "";
        }

        private static Dictionary<string, DocStyle> ReadStyles(Package pkg, PackagePart main, DocModel model)
        {
            var map = new Dictionary<string, DocStyle>(StringComparer.OrdinalIgnoreCase);
            model.Styles.Clear();
            try
            {
                foreach (var rel in main.GetRelationshipsByType(StylesRel))
                {
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(main.Uri, rel.TargetUri));
                    if (part == null) continue;
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                    foreach (XmlNode node in doc.GetElementsByTagName("style", W))
                    {
                        var el = node as XmlElement;
                        if (el == null) continue;
                        string type = Attr(el, "type");
                        if (type != null && type != "paragraph") continue;
                        string id = Attr(el, "styleId");
                        if (string.IsNullOrEmpty(id)) continue;
                        var st = new DocStyle { Id = id };
                        var name = Child(el, "name");
                        if (name != null && !string.IsNullOrWhiteSpace(Attr(name, "val"))) st.Name = Attr(name, "val");
                        var pPr = Child(el, "pPr");
                        if (pPr != null)
                        {
                            var spacing = Child(pPr, "spacing");
                            if (spacing != null)
                            {
                                int after = 0;
                                if (int.TryParse(Attr(spacing, "after"), out after)) st.SpaceAfter = after / 20f;
                            }
                            var jc = Child(pPr, "jc");
                            if (jc != null)
                            {
                                string v = Attr(jc, "val");
                                if (v == "center") st.Align = HAlign.Center;
                                else if (v == "right" || v == "end") st.Align = HAlign.Right;
                                else if (v == "both" || v == "distribute") st.Align = HAlign.Justify;
                            }
                        }
                        var rPr = Child(el, "rPr");
                        if (rPr != null)
                        {
                            var fonts = Child(rPr, "rFonts");
                            if (fonts != null)
                            {
                                string f = Attr(fonts, "eastAsia");
                                if (string.IsNullOrWhiteSpace(f)) f = Attr(fonts, "ascii");
                                if (!string.IsNullOrWhiteSpace(f)) st.Font = f;
                            }
                            if (Child(rPr, "b") != null && Attr(Child(rPr, "b"), "val") != "0") st.Bold = true;
                            if (Child(rPr, "i") != null && Attr(Child(rPr, "i"), "val") != "0") st.Italic = true;
                            var color = Child(rPr, "color");
                            if (color != null)
                            {
                                string cv = Attr(color, "val");
                                if (!string.IsNullOrEmpty(cv) && cv != "auto" && cv.Length >= 6) st.Color = Theme.FromHex(cv, st.Color);
                            }
                            var sz = Child(rPr, "sz");
                            if (sz != null)
                            {
                                int half = 0;
                                if (int.TryParse(Attr(sz, "val"), out half) && half > 0) st.Size = half / 2f;
                            }
                        }
                        map[id] = st;
                        model.Styles.Add(st);
                    }
                    break;
                }
            }
            catch { }
            if (model.Styles.Count == 0)
            {
                model.Styles = DocModel.DefaultStyles();
                foreach (var st in model.Styles) map[st.Id] = st;
            }
            return map;
        }

        private static void ReadParagraph(XmlElement pEl, DocModel model, Package pkg, PackagePart main,
            Dictionary<string, DocStyle> stylesById)
        {
            var para = new DPara();
            para.Image = ReadImage(pEl, pkg, main);
            DocStyle paraStyle = null;
            var pPr = Child(pEl, "pPr");
            if (pPr != null)
            {
                var pStyle = Child(pPr, "pStyle");
                if (pStyle != null && stylesById != null)
                {
                    string id = Attr(pStyle, "val");
                    if (!string.IsNullOrEmpty(id) && stylesById.ContainsKey(id)) paraStyle = stylesById[id];
                    if (paraStyle != null) para.StyleName = paraStyle.Name;
                }
                var jc = Child(pPr, "jc");
                if (jc != null)
                {
                    string val = Attr(jc, "val");
                    if (val == "center") para.Align = HAlign.Center;
                    else if (val == "right" || val == "end") para.Align = HAlign.Right;
                    else if (val == "both" || val == "distribute") para.Align = HAlign.Justify;
                }
                if (Child(pPr, "numPr") != null) para.Bullet = true;
                if (Child(pPr, "pageBreakBefore") != null) para.PageBreakBefore = true;
                var spacing = Child(pPr, "spacing");
                if (spacing != null)
                {
                    string after = Attr(spacing, "after");
                    if (!string.IsNullOrEmpty(after))
                    {
                        int tw;
                        if (int.TryParse(after, out tw)) para.SpaceAfter = tw / 20f;
                    }
                }
            }

            if (paraStyle != null)
            {
                para.SpaceAfter = paraStyle.SpaceAfter;
                if (Child(pPr, "jc") == null) para.Align = paraStyle.Align;
            }

            var runs = pEl.GetElementsByTagName("r", W);
            foreach (XmlNode rn in runs)
            {
                if (!(rn is XmlElement)) continue;
                var runEl = (XmlElement)rn;
                var run = paraStyle == null ? new DRun() : new DRun
                {
                    Font = paraStyle.Font, Size = paraStyle.Size, Bold = paraStyle.Bold,
                    Italic = paraStyle.Italic, Color = paraStyle.Color
                };
                string revName = null;
                XmlNode anc = runEl.ParentNode;
                while (anc != null && anc != pEl)
                {
                    if (anc is XmlElement && (anc.LocalName == "ins" || anc.LocalName == "del")) { revName = anc.LocalName; break; }
                    anc = anc.ParentNode;
                }
                if (revName == "ins") run.Revision = RevisionKind.Insert;
                else if (revName == "del") run.Revision = RevisionKind.Delete;
                var rPr = Child(runEl, "rPr");
                if (rPr != null)
                {
                    if (Child(rPr, "b") != null && Attr(Child(rPr, "b"), "val") != "0" && Attr(Child(rPr, "b"), "val") != "false") run.Bold = true;
                    if (Child(rPr, "i") != null && Attr(Child(rPr, "i"), "val") != "0" && Attr(Child(rPr, "i"), "val") != "false") run.Italic = true;
                    if (Child(rPr, "strike") != null) run.Strike = true;
                    var u = Child(rPr, "u");
                    if (u != null)
                    {
                        string uv = Attr(u, "val");
                        if (uv != "none" && uv != "0") run.Underline = true;
                    }
                    var shd = Child(rPr, "shd");
                    if (shd != null)
                    {
                        string fill = Attr(shd, "fill");
                        if (!string.IsNullOrEmpty(fill) && fill != "auto" && fill.Length >= 6)
                            run.Highlight = Theme.FromHex(fill, Color.Transparent);
                    }
                    var color = Child(rPr, "color");
                    if (color != null)
                    {
                        string cv = Attr(color, "val");
                        if (!string.IsNullOrEmpty(cv) && cv != "auto" && cv.Length >= 6)
                            run.Color = Theme.FromHex(cv, Theme.Text);
                    }
                    var sz = Child(rPr, "sz");
                    if (sz != null)
                    {
                        int half;
                        if (int.TryParse(Attr(sz, "val"), out half) && half > 0) run.Size = half / 2f;
                    }
                    var fonts = Child(rPr, "rFonts");
                    if (fonts != null)
                    {
                        string ea = Attr(fonts, "eastAsia");
                        string ascii = Attr(fonts, "ascii");
                        if (!string.IsNullOrWhiteSpace(ea)) run.Font = ea;
                        else if (!string.IsNullOrWhiteSpace(ascii)) run.Font = ascii;
                    }
                }

                var sb = new StringBuilder();
                foreach (XmlNode cn in runEl.ChildNodes)
                {
                    if (!(cn is XmlElement)) continue;
                    var ce = (XmlElement)cn;
                    if (ce.LocalName == "t" || ce.LocalName == "delText") sb.Append(ce.InnerText);
                    else if (ce.LocalName == "tab") sb.Append('\t');
                    else if (ce.LocalName == "br" || ce.LocalName == "cr") sb.Append('\n');
                    else if (ce.LocalName == "noBreakHyphen") sb.Append('-');
                }
                run.Text = sb.ToString();
                para.Runs.Add(run);
            }

            if (para.Runs.Count == 0)
            {
                para.Runs.Add(new DRun());
            }

            SplitByNewlines(para, model);
        }

        private static void SplitByNewlines(DPara para, DocModel model)
        {
            bool hasNewline = false;
            foreach (var r in para.Runs) if (r.Text.IndexOf('\n') >= 0) { hasNewline = true; break; }
            if (!hasNewline)
            {
                model.Paras.Add(para);
                return;
            }

            var current = new DPara { Align = para.Align, Bullet = para.Bullet, SpaceAfter = para.SpaceAfter, StyleName = para.StyleName };
            foreach (var r in para.Runs)
            {
                string[] parts = r.Text.Split('\n');
                for (int i = 0; i < parts.Length; i++)
                {
                    if (i > 0)
                    {
                        current.EnsureRun();
                        model.Paras.Add(current);
                        current = new DPara { Align = para.Align, Bullet = para.Bullet, SpaceAfter = para.SpaceAfter, StyleName = para.StyleName };
                    }
                    var nr = r.Clone();
                    nr.Text = parts[i];
                    current.Runs.Add(nr);
                }
            }
            current.EnsureRun();
            model.Paras.Add(current);
        }

        private static XmlElement Child(XmlElement el, string localName)
        {
            foreach (XmlNode n in el.ChildNodes)
                if (n is XmlElement && n.LocalName == localName) return (XmlElement)n;
            return null;
        }

        private static string Attr(XmlElement el, string localName)
        {
            if (el == null) return null;
            foreach (XmlAttribute a in el.Attributes)
                if (a.LocalName == localName) return a.Value;
            return null;
        }
    }
}


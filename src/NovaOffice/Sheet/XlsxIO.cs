using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Text;
using System.Xml;
using NovaOffice.Core;

namespace NovaOffice.Sheet
{
    /// <summary>SpreadsheetML 读写（XLSX），含样式与共享字符串解析。</summary>
    public static class XlsxIO
    {
        private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string OfficeDocRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
        private const string WorksheetRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
        private const string StylesRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
        private const string SharedRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
        private const string CommentsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
        private const string VmlRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
        private const string CommentsType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
        private const string VmlType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
        private const string DrawingRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
        private const string ChartRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
        private const string DrawingType = "application/vnd.openxmlformats-officedocument.drawing+xml";
        private const string ChartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
        private const string PivotRel = "urn:novaoffice:2019:pivots";
        private const string PivotType = "application/vnd.novaoffice.spreadsheet.pivots+xml";
        private const string Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        private const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        private const string WorkbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        private const string WorksheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
        private const string StylesType = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";

        // ---------------- 写 ----------------

        public static void Save(Workbook wb, string path)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                Save(wb, fs);
        }

        public static byte[] ToBytes(Workbook wb)
        {
            using (var ms = new MemoryStream())
            {
                Save(wb, ms);
                return ms.ToArray();
            }
        }

        public static Workbook FromBytes(byte[] bytes)
        {
            using (var ms = new MemoryStream(bytes))
                return Load(ms);
        }

        public static void Save(Workbook wb, Stream stream)
        {
            var styles = new StyleRegistry();
            var calc = new CalcEngine(wb);

            using (var pkg = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
            {
                try { pkg.PackageProperties.Creator = "NOVA Office"; } catch { }
                var wbPart = pkg.CreatePart(new Uri("/xl/workbook.xml", UriKind.Relative), WorkbookType);
                pkg.CreateRelationship(new Uri("xl/workbook.xml", UriKind.Relative), TargetMode.Internal, OfficeDocRel);

                var stylePart = pkg.CreatePart(new Uri("/xl/styles.xml", UriKind.Relative), StylesType);
                wbPart.CreateRelationship(new Uri("styles.xml", UriKind.Relative), TargetMode.Internal, StylesRel);

                var sheetParts = new List<PackagePart>();
                var sheetRelIds = new List<string>();
                var legacyRelIds = new List<string>();
                var drawingRelIds = new List<string>();
                int chartNo = 1;
                for (int i = 0; i < wb.Sheets.Count; i++)
                {
                    var part = pkg.CreatePart(new Uri("/xl/worksheets/sheet" + (i + 1) + ".xml", UriKind.Relative), WorksheetType);
                    var rel = wbPart.CreateRelationship(new Uri("worksheets/sheet" + (i + 1) + ".xml", UriKind.Relative), TargetMode.Internal, WorksheetRel);
                    sheetRelIds.Add(rel.Id);
                    sheetParts.Add(part);

                    string legacyId = null;
                    var sh = wb.Sheets[i];
                    if (sh.Comments.Count > 0)
                    {
                        var commentsPart = pkg.CreatePart(new Uri("/xl/comments" + (i + 1) + ".xml", UriKind.Relative), CommentsType);
                        var vmlPart = pkg.CreatePart(new Uri("/xl/drawings/vmlDrawing" + (i + 1) + ".vml", UriKind.Relative), VmlType);
                        part.CreateRelationship(new Uri("../comments" + (i + 1) + ".xml", UriKind.Relative), TargetMode.Internal, CommentsRel);
                        legacyId = part.CreateRelationship(new Uri("../drawings/vmlDrawing" + (i + 1) + ".vml", UriKind.Relative), TargetMode.Internal, VmlRel).Id;
                        WriteCommentsPart(commentsPart, sh);
                        WriteVmlPart(vmlPart, sh);
                    }
                    legacyRelIds.Add(legacyId);

                    string drawingId = null;
                    if (sh.Charts.Count > 0)
                    {
                        var drawingPart = pkg.CreatePart(new Uri("/xl/drawings/drawing" + (i + 1) + ".xml", UriKind.Relative), DrawingType);
                        drawingId = part.CreateRelationship(new Uri("../drawings/drawing" + (i + 1) + ".xml", UriKind.Relative), TargetMode.Internal, DrawingRel).Id;
                        var chartRelIds = new List<string>();
                        foreach (var chart in sh.Charts)
                        {
                            int no = chartNo++;
                            var chartPart = pkg.CreatePart(new Uri("/xl/charts/chart" + no + ".xml", UriKind.Relative), ChartType);
                            chartRelIds.Add(drawingPart.CreateRelationship(new Uri("../charts/chart" + no + ".xml", UriKind.Relative),
                                TargetMode.Internal, ChartRel).Id);
                            WriteChartPart(chartPart, sh, chart, calc);
                        }
                        WriteDrawingPart(drawingPart, sh, chartRelIds);
                    }
                    drawingRelIds.Add(drawingId);
                }

                bool hasPivots = false;
                foreach (var sh in wb.Sheets) if (sh.Pivots.Count > 0) { hasPivots = true; break; }
                if (hasPivots)
                {
                    var pivotPart = pkg.CreatePart(new Uri("/xl/nova/pivots.xml", UriKind.Relative), PivotType);
                    wbPart.CreateRelationship(new Uri("nova/pivots.xml", UriKind.Relative), TargetMode.Internal, PivotRel);
                    WritePivots(pivotPart, wb);
                }

                // 先收集样式
                foreach (var sh in wb.Sheets)
                {
                    foreach (var row in sh.Rows.Values)
                    {
                        foreach (var cell in row.Values)
                        {
                            styles.Register(cell.Style);
                        }
                    }
                }
                WriteStyles(stylePart, styles);

                WriteWorkbook(wbPart, wb, sheetRelIds);
                for (int i = 0; i < wb.Sheets.Count; i++)
                    WriteSheet(sheetParts[i], wb.Sheets[i], styles, calc, legacyRelIds[i], drawingRelIds[i]);
            }
        }

        private static void WriteFormula(XmlWriter w, string value)
        {
            w.WriteStartElement("formula", S);
            w.WriteString(value);
            w.WriteEndElement();
        }

        private static void WriteWorkbook(PackagePart part, Workbook wb, List<string> sheetRelIds)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("workbook", S);
                w.WriteAttributeString("xmlns", "r", null, R);
                w.WriteStartElement("sheets", S);
                for (int i = 0; i < wb.Sheets.Count; i++)
                {
                    w.WriteStartElement("sheet", S);
                    w.WriteAttributeString("name", wb.Sheets[i].Name);
                    w.WriteAttributeString("sheetId", (i + 1).ToString());
                    w.WriteAttributeString("r", "id", R, i < sheetRelIds.Count ? sheetRelIds[i] : "rId" + (i + 1));
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteStartElement("calcPr", S);
                w.WriteAttributeString("calcId", "191029");
                w.WriteAttributeString("fullCalcOnLoad", "1");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private class StyleRegistry
        {
            public readonly List<string> Fonts = new List<string>();
            public readonly List<string> Fills = new List<string>();
            public readonly List<string> Xfs = new List<string>();
            public readonly List<string> Dxfs = new List<string>();
            private readonly Dictionary<string, int> _fontIdx = new Dictionary<string, int>();
            private readonly Dictionary<string, int> _fillIdx = new Dictionary<string, int>();
            private readonly Dictionary<string, int> _xfIdx = new Dictionary<string, int>();
            private readonly Dictionary<string, int> _dxfIdx = new Dictionary<string, int>();

            public StyleRegistry()
            {
                Fills.Add("<fill><patternFill patternType=\"none\"/></fill>");
                Fills.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
                Fonts.Add("<font><sz val=\"11\"/><color rgb=\"FF182028\"/><name val=\"Microsoft YaHei\"/><charset val=\"134\"/></font>");
                Xfs.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
            }

            public int Font(CellStyle st)
            {
                string key = (st.Bold ? "1" : "0") + (st.Italic ? "1" : "0") + Theme.Hex(st.Fg ?? Color.FromArgb(24, 26, 30));
                int idx;
                if (_fontIdx.TryGetValue(key, out idx)) return idx;
                var sb = new StringBuilder();
                sb.Append("<font>");
                if (st.Bold) sb.Append("<b/>");
                if (st.Italic) sb.Append("<i/>");
                sb.Append("<sz val=\"11\"/>");
                sb.Append("<color rgb=\"FF").Append(Theme.Hex(st.Fg ?? Color.FromArgb(24, 26, 30))).Append("\"/>");
                sb.Append("<name val=\"Microsoft YaHei\"/><charset val=\"134\"/>");
                sb.Append("</font>");
                idx = Fonts.Count;
                Fonts.Add(sb.ToString());
                _fontIdx[key] = idx;
                return idx;
            }

            public int Fill(CellStyle st)
            {
                if (st.Bg == null) return 0;
                string key = Theme.Hex(st.Bg.Value);
                int idx;
                if (_fillIdx.TryGetValue(key, out idx)) return idx;
                string xml = "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF" + key + "\"/><bgColor indexed=\"64\"/></patternFill></fill>";
                idx = Fills.Count;
                Fills.Add(xml);
                _fillIdx[key] = idx;
                return idx;
            }

            public int Dxf(Color color)
            {
                string key = Theme.Hex(color);
                int idx;
                if (_dxfIdx.TryGetValue(key, out idx)) return idx;
                string xml = "<dxf><font><color rgb=\"FF" + key + "\"/></font><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF" + key + "\"/><bgColor indexed=\"64\"/></patternFill></fill></dxf>";
                idx = Dxfs.Count;
                Dxfs.Add(xml);
                _dxfIdx[key] = idx;
                return idx;
            }

            public int NumFmtId(CellStyle st)
            {
                switch (st.NumFmt)
                {
                    case 1: return 2;
                    case 2: return 10;
                    case 3: return 164;
                    case 4: return 165;
                    default: return 0;
                }
            }

            public int Register(CellStyle st)
            {
                int font = Font(st);
                int fill = Fill(st);
                int fmt = NumFmtId(st);
                string align = st.Align == CellAlign.Center ? "center" : (st.Align == CellAlign.Right ? "right" : "left");
                string key = font + "|" + fill + "|" + fmt + "|" + align;
                int idx;
                if (_xfIdx.TryGetValue(key, out idx)) return idx;

                var sb = new StringBuilder();
                sb.Append("<xf numFmtId=\"").Append(fmt).Append("\" fontId=\"").Append(font)
                  .Append("\" fillId=\"").Append(fill).Append("\" borderId=\"0\" xfId=\"0\"")
                  .Append(" applyFont=\"1\" applyFill=\"1\" applyNumberFormat=\"1\" applyAlignment=\"1\">");
                sb.Append("<alignment horizontal=\"").Append(align).Append("\" vertical=\"center\"/>");
                sb.Append("</xf>");
                idx = Xfs.Count;
                Xfs.Add(sb.ToString());
                _xfIdx[key] = idx;
                return idx;
            }
        }

        private static void WritePivots(PackagePart part, Workbook wb)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("pivots", "urn:novaoffice:2019:pivots");
                for (int i = 0; i < wb.Sheets.Count; i++)
                    foreach (var p in wb.Sheets[i].Pivots)
                    {
                        w.WriteStartElement("pivot");
                        w.WriteAttributeString("sheet", i.ToString());
                        w.WriteAttributeString("title", p.Title ?? "");
                        w.WriteAttributeString("r1", p.R1.ToString());
                        w.WriteAttributeString("c1", p.C1.ToString());
                        w.WriteAttributeString("r2", p.R2.ToString());
                        w.WriteAttributeString("c2", p.C2.ToString());
                        w.WriteAttributeString("row", p.RowField.ToString());
                        w.WriteAttributeString("col", p.ColField.ToString());
                        w.WriteAttributeString("val", p.ValueField.ToString());
                        w.WriteAttributeString("agg", ((int)p.Agg).ToString());
                        w.WriteAttributeString("ar", p.AnchorRow.ToString());
                        w.WriteAttributeString("ac", p.AnchorCol.ToString());
                        w.WriteAttributeString("width", p.Width.ToString());
                        w.WriteAttributeString("height", p.Height.ToString());
                        w.WriteEndElement();
                    }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void ReadPivots(Package pkg, PackagePart wbPart, Workbook wb)
        {
            try
            {
                foreach (var rel in wbPart.GetRelationships())
                {
                    if (rel.RelationshipType != PivotRel) continue;
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(wbPart.Uri, rel.TargetUri));
                    if (part == null) continue;
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                    foreach (XmlNode node in doc.GetElementsByTagName("pivot"))
                    {
                        var el = node as XmlElement;
                        if (el == null) continue;
                        int si = 0;
                        int.TryParse(el.GetAttribute("sheet"), out si);
                        if (si < 0 || si >= wb.Sheets.Count) continue;
                        var p = new SheetPivot
                        {
                            Title = el.GetAttribute("title"),
                            R1 = IntAttr(el, "r1"), C1 = IntAttr(el, "c1"),
                            R2 = IntAttr(el, "r2"), C2 = IntAttr(el, "c2"),
                            RowField = IntAttr(el, "row"), ColField = IntAttr(el, "col"),
                            ValueField = IntAttr(el, "val"), Agg = (PivotAgg)IntAttr(el, "agg"),
                            AnchorRow = IntAttr(el, "ar"), AnchorCol = IntAttr(el, "ac"),
                            Width = IntAttr(el, "width"), Height = IntAttr(el, "height")
                        };
                        if (p.Width < 160) p.Width = 560;
                        if (p.Height < 100) p.Height = 340;
                        wb.Sheets[si].Pivots.Add(p);
                    }
                }
            }
            catch { }
        }

        private static int IntAttr(XmlElement el, string name)
        {
            int v = 0;
            int.TryParse(el.GetAttribute(name), out v);
            return v;
        }

        private static void WriteStyles(PackagePart part, StyleRegistry reg)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("styleSheet", S);
                w.WriteStartElement("numFmts", S);
                w.WriteAttributeString("count", "2");
                w.WriteStartElement("numFmt", S);
                w.WriteAttributeString("numFmtId", "164");
                w.WriteAttributeString("formatCode", "¥#,##0.00");
                w.WriteEndElement();
                w.WriteStartElement("numFmt", S);
                w.WriteAttributeString("numFmtId", "165");
                w.WriteAttributeString("formatCode", "yyyy-mm-dd");
                w.WriteEndElement();
                w.WriteEndElement();

                w.WriteStartElement("fonts", S);
                w.WriteAttributeString("count", reg.Fonts.Count.ToString());
                foreach (var f in reg.Fonts) w.WriteRaw(f);
                w.WriteEndElement();

                w.WriteStartElement("fills", S);
                w.WriteAttributeString("count", reg.Fills.Count.ToString());
                foreach (var f in reg.Fills) w.WriteRaw(f);
                w.WriteEndElement();

                w.WriteStartElement("borders", S);
                w.WriteAttributeString("count", "1");
                w.WriteRaw("<border><left/><right/><top/><bottom/><diagonal/></border>");
                w.WriteEndElement();

                w.WriteStartElement("cellStyleXfs", S);
                w.WriteAttributeString("count", "1");
                w.WriteRaw("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>");
                w.WriteEndElement();

                w.WriteStartElement("cellXfs", S);
                w.WriteAttributeString("count", reg.Xfs.Count.ToString());
                foreach (var x in reg.Xfs) w.WriteRaw(x);
                w.WriteEndElement();

                w.WriteStartElement("cellStyles", S);
                w.WriteAttributeString("count", "1");
                w.WriteRaw("<cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/>");
                w.WriteEndElement();

                if (reg.Dxfs.Count > 0)
                {
                    w.WriteStartElement("dxfs", S);
                    w.WriteAttributeString("count", reg.Dxfs.Count.ToString());
                    foreach (var d in reg.Dxfs) w.WriteRaw(d);
                    w.WriteEndElement();
                }

                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static string ValidationType(ValidationKind kind)
        {
            switch (kind)
            {
                case ValidationKind.Whole: return "whole";
                case ValidationKind.Decimal: return "decimal";
                case ValidationKind.Date: return "date";
                case ValidationKind.TextLength: return "textLength";
                case ValidationKind.Custom: return "custom";
                default: return "list";
            }
        }

        private static string ValidationOperator(ValidationOp op)
        {
            switch (op)
            {
                case ValidationOp.NotBetween: return "notBetween";
                case ValidationOp.Greater: return "greaterThan";
                case ValidationOp.Less: return "lessThan";
                case ValidationOp.Equal: return "equal";
                case ValidationOp.NotEqual: return "notEqual";
                default: return "between";
            }
        }

        private static string ValidationFormula(string value, ValidationKind kind)
        {
            string s = (value ?? "").Trim();
            if (kind == ValidationKind.Date && DateTime.TryParse(s, out var dt))
                return dt.ToOADate().ToString(CultureInfo.InvariantCulture);
            return s;
        }

        private static void WriteDrawingPart(PackagePart part, SheetModel sh, List<string> chartRelIds)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("xdr", "wsDr", Xdr);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);
                for (int i = 0; i < sh.Charts.Count; i++)
                {
                    var ch = sh.Charts[i];
                    long cx = Math.Max(1, ch.Width) * 9525L;
                    long cy = Math.Max(1, ch.Height) * 9525L;
                    w.WriteStartElement("xdr", "oneCellAnchor", Xdr);
                    w.WriteStartElement("xdr", "from", Xdr);
                    w.WriteElementString("xdr", "col", Xdr, ch.AnchorCol.ToString());
                    w.WriteElementString("xdr", "colOff", Xdr, "0");
                    w.WriteElementString("xdr", "row", Xdr, ch.AnchorRow.ToString());
                    w.WriteElementString("xdr", "rowOff", Xdr, "0");
                    w.WriteEndElement();
                    w.WriteStartElement("xdr", "ext", Xdr);
                    w.WriteAttributeString("cx", cx.ToString());
                    w.WriteAttributeString("cy", cy.ToString());
                    w.WriteEndElement();
                    w.WriteStartElement("xdr", "graphicFrame", Xdr);
                    w.WriteAttributeString("macro", "");
                    w.WriteStartElement("xdr", "nvGraphicFramePr", Xdr);
                    w.WriteStartElement("xdr", "cNvPr", Xdr);
                    w.WriteAttributeString("id", (i + 2).ToString());
                    w.WriteAttributeString("name", "Chart " + (i + 1));
                    w.WriteEndElement();
                    w.WriteStartElement("xdr", "cNvGraphicFramePr", Xdr);
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteStartElement("xdr", "xfrm", Xdr);
                    w.WriteStartElement("a", "off", A); w.WriteAttributeString("x", "0"); w.WriteAttributeString("y", "0"); w.WriteEndElement();
                    w.WriteStartElement("a", "ext", A); w.WriteAttributeString("cx", cx.ToString()); w.WriteAttributeString("cy", cy.ToString()); w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteStartElement("a", "graphic", A);
                    w.WriteStartElement("a", "graphicData", A);
                    w.WriteAttributeString("uri", ChartUri);
                    w.WriteStartElement("c", "chart", C);
                    w.WriteAttributeString("r", "id", R, chartRelIds[i]);
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteStartElement("xdr", "clientData", Xdr);
                    w.WriteEndElement();
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteChartPart(PackagePart part, SheetModel sh, SheetChart ch, CalcEngine calc)
        {
            var d = ChartRender.Extract(sh, ch, calc);
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("c", "chartSpace", C);
                w.WriteAttributeString("xmlns", "a", null, A);
                w.WriteAttributeString("xmlns", "r", null, R);
                ValEl(w, "roundedCorners", "0");
                w.WriteStartElement("c", "chart", C);
                if (!string.IsNullOrWhiteSpace(ch.Title))
                {
                    w.WriteStartElement("c", "title", C);
                    w.WriteStartElement("c", "tx", C);
                    w.WriteStartElement("c", "rich", C);
                    w.WriteStartElement("a", "bodyPr", A); w.WriteEndElement();
                    w.WriteStartElement("a", "lstStyle", A); w.WriteEndElement();
                    w.WriteStartElement("a", "p", A);
                    w.WriteStartElement("a", "r", A);
                    w.WriteStartElement("a", "rPr", A);
                    w.WriteAttributeString("lang", "zh-CN");
                    w.WriteAttributeString("sz", "1200");
                    w.WriteAttributeString("b", "1");
                    w.WriteEndElement();
                    w.WriteStartElement("a", "t", A); w.WriteString(ch.Title); w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteStartElement("a", "endParaRPr", A); w.WriteAttributeString("lang", "zh-CN"); w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    ValEl(w, "overlay", "0");
                    w.WriteEndElement();
                }
                w.WriteStartElement("c", "plotArea", C);
                w.WriteStartElement("c", "layout", C); w.WriteEndElement();
                WriteChartType(w, ch, d, sh);
                if (ch.Kind != SheetChartKind.Pie)
                {
                    WriteCategoryAxis(w);
                    WriteValueAxis(w);
                }
                w.WriteEndElement();
                if (ch.ShowLegend)
                {
                    w.WriteStartElement("c", "legend", C);
                    ValEl(w, "legendPos", "r");
                    ValEl(w, "overlay", "0");
                    w.WriteEndElement();
                }
                ValEl(w, "plotVisOnly", "1");
                ValEl(w, "dispBlanksAs", "gap");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteChartType(XmlWriter w, SheetChart ch, ChartRender.Data d, SheetModel sh)
        {
            string root;
            switch (ch.Kind)
            {
                case SheetChartKind.Line: root = "lineChart"; break;
                case SheetChartKind.Pie: root = "pieChart"; break;
                case SheetChartKind.Area: root = "areaChart"; break;
                case SheetChartKind.Bar: root = "barChart"; break;
                default: root = "barChart"; break;
            }
            w.WriteStartElement("c", root, C);
            if (root == "barChart")
            {
                ValEl(w, "barDir", ch.Kind == SheetChartKind.Bar ? "bar" : "col");
                ValEl(w, "grouping", "clustered");
                ValEl(w, "varyColors", "0");
            }
            else if (root == "lineChart")
            {
                ValEl(w, "grouping", "standard");
                ValEl(w, "varyColors", "0");
            }
            else if (root == "areaChart")
            {
                ValEl(w, "grouping", "standard");
                ValEl(w, "varyColors", "0");
            }
            else ValEl(w, "varyColors", "1");

            WriteSeries(w, ch, d, root, sh);
            if (root == "pieChart") ValEl(w, "firstSliceAng", "0");
            if (root == "barChart")
            {
                ValEl(w, "gapWidth", "60");
                ValEl(w, "overlap", "0");
            }
            if (root != "pieChart")
            {
                w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "111111111"); w.WriteEndElement();
                w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "222222222"); w.WriteEndElement();
            }
            w.WriteEndElement();
        }

        private static void WriteSeries(XmlWriter w, SheetChart ch, ChartRender.Data d, string root, SheetModel sh)
        {
            w.WriteStartElement("c", "ser", C);
            ValEl(w, "idx", "0");
            ValEl(w, "order", "0");
            w.WriteStartElement("c", "tx", C);
            w.WriteElementString("c", "v", C, d.SeriesName);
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
                ValEl(w, "symbol", "circle");
                ValEl(w, "size", "5");
                w.WriteEndElement();
            }

            int r1 = d.StartRow, r2 = r1 + Math.Max(0, d.Categories.Count - 1);
            w.WriteStartElement("c", "cat", C);
            w.WriteStartElement("c", "strRef", C);
            w.WriteStartElement("c", "f", C);
            w.WriteString(QuoteSheet(sh.Name) + "!$" + SheetUtil.ColumnName(ch.C1) + "$" + (r1 + 1) + ":$" + SheetUtil.ColumnName(ch.C1) + "$" + (r2 + 1));
            w.WriteEndElement();
            w.WriteStartElement("c", "strCache", C);
            ValEl(w, "ptCount", d.Categories.Count.ToString());
            for (int i = 0; i < d.Categories.Count; i++)
            {
                w.WriteStartElement("c", "pt", C); w.WriteAttributeString("idx", i.ToString());
                w.WriteElementString("c", "v", C, d.Categories[i]); w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("c", "val", C);
            w.WriteStartElement("c", "numRef", C);
            w.WriteStartElement("c", "f", C);
            w.WriteString(QuoteSheet(sh.Name) + "!$" + SheetUtil.ColumnName(ch.C2) + "$" + (r1 + 1) + ":$" + SheetUtil.ColumnName(ch.C2) + "$" + (r2 + 1));
            w.WriteEndElement();
            w.WriteStartElement("c", "numCache", C);
            w.WriteElementString("c", "formatCode", C, "General");
            ValEl(w, "ptCount", d.Values.Count.ToString());
            for (int i = 0; i < d.Values.Count; i++)
            {
                w.WriteStartElement("c", "pt", C); w.WriteAttributeString("idx", i.ToString());
                w.WriteElementString("c", "v", C, d.Values[i].ToString("R", CultureInfo.InvariantCulture)); w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement();

            if (root == "lineChart") ValEl(w, "smooth", "0");
            w.WriteEndElement();
        }

        private static string QuoteSheet(string name)
        {
            return "'" + (name ?? "Sheet1").Replace("'", "''") + "'";
        }

        private static void ValEl(XmlWriter w, string local, string value)
        {
            w.WriteStartElement("c", local, C);
            w.WriteAttributeString("val", value);
            w.WriteEndElement();
        }

        private static void WriteCategoryAxis(XmlWriter w)
        {
            w.WriteStartElement("c", "catAx", C);
            w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "111111111"); w.WriteEndElement();
            w.WriteStartElement("c", "scaling", C); ValEl(w, "orientation", "minMax"); w.WriteEndElement();
            ValEl(w, "delete", "0");
            ValEl(w, "axPos", "b");
            ValEl(w, "majorTickMark", "out");
            ValEl(w, "minorTickMark", "none");
            ValEl(w, "tickLblPos", "nextTo");
            w.WriteStartElement("c", "crossAx", C); w.WriteAttributeString("val", "222222222"); w.WriteEndElement();
            ValEl(w, "crosses", "autoZero");
            ValEl(w, "auto", "1");
            ValEl(w, "lblAlgn", "ctr");
            ValEl(w, "lblOffset", "100");
            ValEl(w, "noMultiLvlLbl", "0");
            w.WriteEndElement();
        }

        private static void WriteValueAxis(XmlWriter w)
        {
            w.WriteStartElement("c", "valAx", C);
            w.WriteStartElement("c", "axId", C); w.WriteAttributeString("val", "222222222"); w.WriteEndElement();
            w.WriteStartElement("c", "scaling", C); ValEl(w, "orientation", "minMax"); w.WriteEndElement();
            ValEl(w, "delete", "0");
            ValEl(w, "axPos", "l");
            w.WriteStartElement("c", "majorGridlines", C); w.WriteEndElement();
            w.WriteStartElement("c", "numFmt", C);
            w.WriteAttributeString("formatCode", "General");
            w.WriteAttributeString("sourceLinked", "1");
            w.WriteEndElement();
            ValEl(w, "majorTickMark", "out");
            ValEl(w, "minorTickMark", "none");
            ValEl(w, "tickLblPos", "nextTo");
            w.WriteStartElement("c", "crossAx", C); w.WriteAttributeString("val", "111111111"); w.WriteEndElement();
            ValEl(w, "crosses", "autoZero");
            ValEl(w, "crossBetween", "midCat");
            w.WriteEndElement();
        }

        private static void WriteCommentsPart(PackagePart part, SheetModel sh)
        {
            var authors = new List<string>();
            foreach (var c in sh.Comments) if (!authors.Contains(c.Author)) authors.Add(c.Author);
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("comments", S);
                w.WriteStartElement("authors", S);
                foreach (var a in authors) w.WriteElementString("author", S, a);
                w.WriteEndElement();
                w.WriteStartElement("commentList", S);
                foreach (var c in sh.Comments)
                {
                    w.WriteStartElement("comment", S);
                    w.WriteAttributeString("ref", SheetUtil.ColumnName(c.C) + (c.R + 1));
                    w.WriteAttributeString("authorId", authors.IndexOf(c.Author).ToString());
                    w.WriteStartElement("text", S);
                    w.WriteStartElement("r", S);
                    w.WriteStartElement("t", S);
                    w.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    w.WriteString(c.Text ?? "");
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteVmlPart(PackagePart part, SheetModel sh)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("xml");
                w.WriteAttributeString("xmlns", "v", null, "urn:schemas-microsoft-com:vml");
                w.WriteAttributeString("xmlns", "o", null, "urn:schemas-microsoft-com:office:office");
                w.WriteAttributeString("xmlns", "x", null, "urn:schemas-microsoft-com:office:excel");
                w.WriteStartElement("o", "shapelayout", "urn:schemas-microsoft-com:office:office");
                w.WriteAttributeString("v", "ext", "urn:schemas-microsoft-com:vml", "edit");
                w.WriteStartElement("o", "idmap", "urn:schemas-microsoft-com:office:office");
                w.WriteAttributeString("v", "ext", "urn:schemas-microsoft-com:vml", "edit");
                w.WriteAttributeString("data", "1");
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("v", "shapetype", "urn:schemas-microsoft-com:vml");
                w.WriteAttributeString("id", "_x0000_t202");
                w.WriteAttributeString("coordsize", "21600,21600");
                w.WriteAttributeString("o", "spt", "urn:schemas-microsoft-com:office:office", "202");
                w.WriteAttributeString("path", "m,l,21600r21600,l21600,xe");
                w.WriteStartElement("v", "stroke", "urn:schemas-microsoft-com:vml");
                w.WriteAttributeString("joinstyle", "miter");
                w.WriteEndElement();
                w.WriteStartElement("v", "path", "urn:schemas-microsoft-com:vml");
                w.WriteAttributeString("gradientshapeok", "t");
                w.WriteAttributeString("o", "connecttype", "urn:schemas-microsoft-com:office:office", "rect");
                w.WriteEndElement();
                w.WriteEndElement();

                int idx = 0;
                foreach (var c in sh.Comments)
                {
                    w.WriteStartElement("v", "shape", "urn:schemas-microsoft-com:vml");
                    w.WriteAttributeString("id", "_x0000_s" + (1025 + idx));
                    w.WriteAttributeString("type", "#_x0000_t202");
                    w.WriteAttributeString("style", "position:absolute;margin-left:80pt;margin-top:2pt;width:120pt;height:60pt;visibility:hidden");
                    w.WriteAttributeString("fillcolor", "#ffffe1");
                    w.WriteStartElement("v", "fill", "urn:schemas-microsoft-com:vml");
                    w.WriteAttributeString("color2", "#ffffe1");
                    w.WriteEndElement();
                    w.WriteStartElement("v", "textbox", "urn:schemas-microsoft-com:vml");
                    w.WriteAttributeString("style", "mso-direction-alt:auto");
                    w.WriteStartElement("div");
                    w.WriteAttributeString("style", "text-align:left");
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteStartElement("x", "ClientData", "urn:schemas-microsoft-com:office:excel");
                    w.WriteAttributeString("ObjectType", "Note");
                    w.WriteStartElement("x", "MoveWithCells", "urn:schemas-microsoft-com:office:excel");
                    w.WriteEndElement();
                    w.WriteStartElement("x", "SizeWithCells", "urn:schemas-microsoft-com:office:excel");
                    w.WriteEndElement();
                    w.WriteStartElement("x", "Anchor", "urn:schemas-microsoft-com:office:excel");
                    w.WriteString((c.C + 1) + ", 15, " + c.R + ", 2, " + (c.C + 3) + ", 15, " + (c.R + 4) + ", 2");
                    w.WriteEndElement();
                    w.WriteStartElement("x", "AutoFill", "urn:schemas-microsoft-com:office:excel");
                    w.WriteString("False");
                    w.WriteEndElement();
                    w.WriteStartElement("x", "Row", "urn:schemas-microsoft-com:office:excel");
                    w.WriteString(c.R.ToString());
                    w.WriteEndElement();
                    w.WriteStartElement("x", "Column", "urn:schemas-microsoft-com:office:excel");
                    w.WriteString(c.C.ToString());
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                    idx++;
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        private static void WriteSheet(PackagePart part, SheetModel sh, StyleRegistry reg, CalcEngine calc, string legacyRelId, string drawingRelId)
        {
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
            using (var s = part.GetStream(FileMode.Create, FileAccess.Write))
            using (var w = XmlWriter.Create(s, settings))
            {
                w.WriteStartDocument(true);
                w.WriteStartElement("worksheet", S);
                w.WriteAttributeString("xmlns", "r", null, R);

                int ur = sh.UsedRows, uc = sh.UsedCols;
                w.WriteStartElement("dimension", S);
                w.WriteAttributeString("ref", "A1:" + SheetUtil.ColumnName(Math.Max(0, uc)) + (Math.Max(0, ur) + 1));
                w.WriteEndElement();

                w.WriteStartElement("sheetViews", S);
                w.WriteStartElement("sheetView", S);
                w.WriteAttributeString("showGridLines", "1");
                w.WriteAttributeString("workbookViewId", "0");
                if (sh.FreezeRows > 0 || sh.FreezeCols > 0)
                {
                    w.WriteStartElement("pane", S);
                    w.WriteAttributeString("xSplit", sh.FreezeCols.ToString());
                    w.WriteAttributeString("ySplit", sh.FreezeRows.ToString());
                    w.WriteAttributeString("topLeftCell", SheetUtil.ColumnName(sh.FreezeCols) + (sh.FreezeRows + 1));
                    w.WriteAttributeString("activePane", "bottomRight");
                    w.WriteAttributeString("state", "frozen");
                    w.WriteEndElement();
                    w.WriteStartElement("selection", S);
                    w.WriteAttributeString("pane", "bottomRight");
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();

                w.WriteStartElement("sheetFormatPr", S);
                w.WriteAttributeString("defaultRowHeight", "18");
                w.WriteEndElement();

                w.WriteStartElement("cols", S);
                for (int c = 0; c <= uc; c++)
                {
                    w.WriteStartElement("col", S);
                    w.WriteAttributeString("min", (c + 1).ToString());
                    w.WriteAttributeString("max", (c + 1).ToString());
                    w.WriteAttributeString("width", "14");
                    w.WriteAttributeString("customWidth", "1");
                    w.WriteEndElement();
                }
                w.WriteEndElement();

                w.WriteStartElement("sheetData", S);

                var rowKeys = new List<int>(sh.Rows.Keys);
                rowKeys.Sort();
                foreach (int r in rowKeys)
                {
                    var row = sh.Rows[r];
                    if (row.Count == 0) continue;
                    w.WriteStartElement("row", S);
                    w.WriteAttributeString("r", (r + 1).ToString());
                    w.WriteAttributeString("ht", "20");
                    w.WriteAttributeString("customHeight", "1");
                    if (sh.IsRowHidden(r)) w.WriteAttributeString("hidden", "1");

                    var keys = new List<int>(row.Keys);
                    keys.Sort();
                    foreach (int c in keys)
                    {
                        var cell = row[c];
                        string rw = cell.Raw ?? "";
                        bool hasStyle = !cell.Style.IsDefault;
                        bool hasFormula = rw.StartsWith("=");
                        if (rw.Length == 0 && !hasStyle) continue;
                        if (rw.Length == 0 && hasStyle && !hasFormula)
                        {
                            w.WriteStartElement("c", S);
                            w.WriteAttributeString("r", SheetUtil.ColumnName(c) + (r + 1));
                            w.WriteAttributeString("s", reg.Register(cell.Style).ToString());
                            w.WriteEndElement();
                            continue;
                        }

                        w.WriteStartElement("c", S);
                        w.WriteAttributeString("r", SheetUtil.ColumnName(c) + (r + 1));
                        w.WriteAttributeString("s", reg.Register(cell.Style).ToString());

                        if (hasFormula)
                        {
                            string formula = rw.Substring(1);
                            object v = calc.EvalFormula(sh, formula);
                            bool isError = v is CalcError;
                            string text = null;
                            if (!isError && !(v is double))
                                text = v == null ? "" : Convert.ToString(v, CultureInfo.InvariantCulture);
                            if (isError) w.WriteAttributeString("t", "e");
                            else if (text != null && text.Length > 0) w.WriteAttributeString("t", "str");

                            w.WriteStartElement("f", S);
                            w.WriteString(formula);
                            w.WriteEndElement();

                            if (v is double)
                            {
                                w.WriteStartElement("v", S);
                                w.WriteString(((double)v).ToString("R", CultureInfo.InvariantCulture));
                                w.WriteEndElement();
                            }
                            else if (isError)
                            {
                                w.WriteStartElement("v", S);
                                w.WriteString(((CalcError)v).Code);
                                w.WriteEndElement();
                            }
                            else if (text != null && text.Length > 0)
                            {
                                w.WriteStartElement("v", S);
                                w.WriteString(text);
                                w.WriteEndElement();
                            }
                        }
                        else
                        {
                            double d;
                            if (double.TryParse(rw, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                            {
                                w.WriteStartElement("v", S);
                                w.WriteString(d.ToString("R", CultureInfo.InvariantCulture));
                                w.WriteEndElement();
                            }
                            else
                            {
                                w.WriteAttributeString("t", "inlineStr");
                                w.WriteStartElement("is", S);
                                w.WriteStartElement("t", S);
                                w.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                                w.WriteString(rw);
                                w.WriteEndElement();
                                w.WriteEndElement();
                            }
                        }
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }

                w.WriteEndElement();
                if (sh.Filter != null)
                {
                    var f = sh.Filter;
                    w.WriteStartElement("autoFilter", S);
                    w.WriteAttributeString("ref", f.Ref);
                    w.WriteStartElement("filterColumn", S);
                    w.WriteAttributeString("colId", (f.Column - f.C1).ToString());
                    w.WriteStartElement("filters", S);
                    foreach (string val in f.Allowed)
                    {
                        w.WriteStartElement("filter", S);
                        w.WriteAttributeString("val", val);
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                    w.WriteEndElement();
                    w.WriteEndElement();
                }
                if (sh.Merges.Count > 0)
                {
                    w.WriteStartElement("mergeCells", S);
                    w.WriteAttributeString("count", sh.Merges.Count.ToString());
                    foreach (var m in sh.Merges)
                    {
                        w.WriteStartElement("mergeCell", S);
                        w.WriteAttributeString("ref", m.Ref);
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }
                if (sh.Conditionals.Count > 0)
                {
                    int priority = 1;
                    foreach (var cf in sh.Conditionals)
                    {
                        w.WriteStartElement("conditionalFormatting", S);
                        w.WriteAttributeString("sqref", cf.Ref);
                        w.WriteStartElement("cfRule", S);
                        int dxf = reg.Dxf(cf.Color);
                        switch (cf.Kind)
                        {
                            case CondFmtKind.Greater:
                                w.WriteAttributeString("type", "cellIs");
                                w.WriteAttributeString("operator", "greaterThan");
                                w.WriteAttributeString("dxfId", dxf.ToString());
                                w.WriteAttributeString("priority", priority.ToString());
                                WriteFormula(w, cf.Value1.ToString(CultureInfo.InvariantCulture));
                                break;
                            case CondFmtKind.Less:
                                w.WriteAttributeString("type", "cellIs");
                                w.WriteAttributeString("operator", "lessThan");
                                w.WriteAttributeString("dxfId", dxf.ToString());
                                w.WriteAttributeString("priority", priority.ToString());
                                WriteFormula(w, cf.Value1.ToString(CultureInfo.InvariantCulture));
                                break;
                            case CondFmtKind.Equal:
                                w.WriteAttributeString("type", "cellIs");
                                w.WriteAttributeString("operator", "equal");
                                w.WriteAttributeString("dxfId", dxf.ToString());
                                w.WriteAttributeString("priority", priority.ToString());
                                WriteFormula(w, cf.Value1.ToString(CultureInfo.InvariantCulture));
                                break;
                            case CondFmtKind.Between:
                                w.WriteAttributeString("type", "cellIs");
                                w.WriteAttributeString("operator", "between");
                                w.WriteAttributeString("dxfId", dxf.ToString());
                                w.WriteAttributeString("priority", priority.ToString());
                                WriteFormula(w, Math.Min(cf.Value1, cf.Value2).ToString(CultureInfo.InvariantCulture));
                                WriteFormula(w, Math.Max(cf.Value1, cf.Value2).ToString(CultureInfo.InvariantCulture));
                                break;
                            case CondFmtKind.ContainsText:
                                w.WriteAttributeString("type", "containsText");
                                w.WriteAttributeString("operator", "containsText");
                                w.WriteAttributeString("text", cf.Text);
                                w.WriteAttributeString("dxfId", dxf.ToString());
                                w.WriteAttributeString("priority", priority.ToString());
                                WriteFormula(w, "NOT(ISERROR(SEARCH(\"" + cf.Text.Replace("\"", "\"\"") + "\"," + cf.Ref.Split(':')[0] + "))");
                                break;
                            case CondFmtKind.Duplicate:
                                w.WriteAttributeString("type", "duplicateValues");
                                w.WriteAttributeString("dxfId", dxf.ToString());
                                w.WriteAttributeString("priority", priority.ToString());
                                break;
                            case CondFmtKind.ColorScale:
                                w.WriteAttributeString("type", "colorScale");
                                w.WriteAttributeString("priority", priority.ToString());
                                w.WriteStartElement("colorScale", S);
                                w.WriteStartElement("cfvo", S); w.WriteAttributeString("type", "min"); w.WriteEndElement();
                                w.WriteStartElement("cfvo", S); w.WriteAttributeString("type", "max"); w.WriteEndElement();
                                w.WriteStartElement("color", S); w.WriteAttributeString("rgb", "FFF8696B"); w.WriteEndElement();
                                w.WriteStartElement("color", S); w.WriteAttributeString("rgb", "FFFFEB84"); w.WriteEndElement();
                                w.WriteStartElement("color", S); w.WriteAttributeString("rgb", "FF63BE7B"); w.WriteEndElement();
                                w.WriteEndElement();
                                break;
                            case CondFmtKind.DataBar:
                                w.WriteAttributeString("type", "dataBar");
                                w.WriteAttributeString("priority", priority.ToString());
                                w.WriteStartElement("dataBar", S);
                                w.WriteAttributeString("showValue", "1");
                                w.WriteStartElement("cfvo", S); w.WriteAttributeString("type", "min"); w.WriteEndElement();
                                w.WriteStartElement("cfvo", S); w.WriteAttributeString("type", "max"); w.WriteEndElement();
                                w.WriteStartElement("color", S); w.WriteAttributeString("rgb", "FF" + Theme.Hex(cf.Color)); w.WriteEndElement();
                                w.WriteEndElement();
                                break;
                        }
                        w.WriteEndElement();
                        w.WriteEndElement();
                        priority++;
                    }
                }
                if (sh.Validations.Count > 0)
                {
                    w.WriteStartElement("dataValidations", S);
                    int written = 0;
                    foreach (var v in sh.Validations)
                        if (v.Kind != ValidationKind.List || v.Options.Count > 0) written++;
                    w.WriteAttributeString("count", written.ToString());
                    foreach (var v in sh.Validations)
                    {
                        if (v.Kind == ValidationKind.List && v.Options.Count == 0) continue;
                        w.WriteStartElement("dataValidation", S);
                        w.WriteAttributeString("type", ValidationType(v.Kind));
                        if (v.Kind != ValidationKind.List && v.Kind != ValidationKind.Custom)
                            w.WriteAttributeString("operator", ValidationOperator(v.Op));
                        w.WriteAttributeString("allowBlank", "1");
                        w.WriteAttributeString("showErrorMessage", "1");
                        w.WriteAttributeString("sqref", v.Ref);
                        w.WriteStartElement("formula1", S);
                        if (v.Kind == ValidationKind.List)
                            w.WriteString("\"" + string.Join(",", v.Options.ToArray()).Replace("\"", "\"\"") + "\"");
                        else w.WriteString(ValidationFormula(v.Value1, v.Kind));
                        w.WriteEndElement();
                        if ((v.Op == ValidationOp.Between || v.Op == ValidationOp.NotBetween) &&
                            v.Kind != ValidationKind.List && v.Kind != ValidationKind.Custom)
                        {
                            w.WriteStartElement("formula2", S);
                            w.WriteString(ValidationFormula(v.Value2, v.Kind));
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }
                w.WriteStartElement("pageMargins", S);
                w.WriteAttributeString("left", "0.7");
                w.WriteAttributeString("right", "0.7");
                w.WriteAttributeString("top", "0.75");
                w.WriteAttributeString("bottom", "0.75");
                w.WriteAttributeString("header", "0.3");
                w.WriteAttributeString("footer", "0.3");
                w.WriteEndElement();
                if (drawingRelId != null)
                {
                    w.WriteStartElement("drawing", S);
                    w.WriteAttributeString("r", "id", R, drawingRelId);
                    w.WriteEndElement();
                }
                if (legacyRelId != null)
                {
                    w.WriteStartElement("legacyDrawing", S);
                    w.WriteAttributeString("r", "id", R, legacyRelId);
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
        }

        // ---------------- 读 ----------------

        public static Workbook Load(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                return Load(fs);
        }

        public static Workbook Load(Stream stream)
        {
            var wb = new Workbook();
            using (var pkg = Package.Open(stream, FileMode.Open, FileAccess.Read))
            {
                PackagePart wbPart = null;
                try
                {
                    foreach (var rel in pkg.GetRelationshipsByType(OfficeDocRel))
                    {
                        wbPart = pkg.GetPart(rel.TargetUri);
                        if (wbPart != null) break;
                    }
                }
                catch { }
                if (wbPart == null) wbPart = pkg.GetPart(new Uri("/xl/workbook.xml", UriKind.Relative));

                var wbDoc = new XmlDocument();
                using (var s = wbPart.GetStream(FileMode.Open, FileAccess.Read)) wbDoc.Load(s);

                var sheetEls = wbDoc.GetElementsByTagName("sheet", S);
                var relMap = new Dictionary<string, PackagePart>();
                foreach (var rel in wbPart.GetRelationships())
                {
                    if (!rel.TargetMode.Equals(TargetMode.Internal)) continue;
                    if (rel.RelationshipType == WorksheetRel)
                    {
                        try { relMap[rel.Id] = pkg.GetPart(PackUriHelper.ResolvePartUri(wbPart.Uri, rel.TargetUri)); } catch { }
                    }
                }

                PackagePart sharedPart = null;
                foreach (var rel in wbPart.GetRelationships())
                    if (rel.RelationshipType == SharedRel)
                        try { sharedPart = pkg.GetPart(PackUriHelper.ResolvePartUri(wbPart.Uri, rel.TargetUri)); } catch { }

                List<string> shared = new List<string>();
                if (sharedPart != null)
                {
                    var sd = new XmlDocument();
                    using (var s = sharedPart.GetStream(FileMode.Open, FileAccess.Read)) sd.Load(s);
                    foreach (XmlNode si in sd.GetElementsByTagName("si", S))
                        shared.Add(si.InnerText);
                }

                PackagePart stylePart = null;
                foreach (var rel in wbPart.GetRelationships())
                    if (rel.RelationshipType == StylesRel)
                        try { stylePart = pkg.GetPart(PackUriHelper.ResolvePartUri(wbPart.Uri, rel.TargetUri)); } catch { }
                var styleReader = new StyleReader(stylePart);

                for (int i = 0; i < sheetEls.Count; i++)
                {
                    var el = (XmlElement)sheetEls[i];
                    string name = el.GetAttribute("name");
                    string rid = null;
                    foreach (XmlAttribute a in el.Attributes)
                        if (a.LocalName == "id" && a.NamespaceURI == R) rid = a.Value;
                    var part = rid != null ? (relMap.ContainsKey(rid) ? relMap[rid] : null) : null;
                    if (part == null) continue;

                    var sh = new SheetModel { Name = name ?? ("Sheet" + (i + 1)) };
                    ReadSheet(pkg, part, sh, shared, styleReader);
                    wb.Sheets.Add(sh);
                }

                ReadPivots(pkg, wbPart, wb);
                if (wb.Sheets.Count == 0) wb.Sheets.Add(new SheetModel { Name = "Sheet1" });
            }
            wb.Active = 0;
            return wb;
        }

        private class XfInfo
        {
            public int NumFmtId;
            public bool Bold;
            public bool Italic;
            public Color? Fg;
            public Color? Bg;
            public CellAlign Align = CellAlign.Left;
        }

        private class StyleReader
        {
            private readonly List<XfInfo> _xfs = new List<XfInfo>();
            private readonly List<Color?> _dxfColors = new List<Color?>();
            private readonly Dictionary<int, string> _customFmt = new Dictionary<int, string>();

            public StyleReader(PackagePart part)
            {
                try
                {
                    if (part == null) return;
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);

                    foreach (XmlNode n in doc.GetElementsByTagName("numFmt", S))
                    {
                        var e = (XmlElement)n;
                        int id = 0;
                        int.TryParse(e.GetAttribute("numFmtId"), out id);
                        _customFmt[id] = e.GetAttribute("formatCode");
                    }

                    var fonts = new List<Tuple<bool, bool, Color?>>();
                    foreach (XmlNode n in doc.GetElementsByTagName("font", S))
                    {
                        var e = (XmlElement)n;
                        bool bold = e.GetElementsByTagName("b", S).Count > 0;
                        bool italic = e.GetElementsByTagName("i", S).Count > 0;
                        Color? color = null;
                        var colors = e.GetElementsByTagName("color", S);
                        if (colors.Count > 0)
                        {
                            string rgb = ((XmlElement)colors[0]).GetAttribute("rgb");
                            if (string.IsNullOrEmpty(rgb)) rgb = ((XmlElement)colors[0]).GetAttribute("theme");
                            color = Theme.FromHex(rgb, Color.FromArgb(24, 26, 30));
                        }
                        fonts.Add(Tuple.Create(bold, italic, color));
                    }

                    var fills = new List<Color?>();
                    foreach (XmlNode n in doc.GetElementsByTagName("fill", S))
                    {
                        var e = (XmlElement)n;
                        Color? bg = null;
                        var pf = e.GetElementsByTagName("patternFill", S);
                        if (pf.Count > 0)
                        {
                            var fg = ((XmlElement)pf[0]).GetElementsByTagName("fgColor", S);
                            if (fg.Count > 0)
                            {
                                string rgb = ((XmlElement)fg[0]).GetAttribute("rgb");
                                if (!string.IsNullOrEmpty(rgb)) bg = Theme.FromHex(rgb, Color.White);
                            }
                        }
                        fills.Add(bg);
                    }

                    var dxfRoot = doc.GetElementsByTagName("dxfs", S);
                    if (dxfRoot.Count > 0)
                    {
                        foreach (XmlNode n in dxfRoot[0].ChildNodes)
                        {
                            if (!(n is XmlElement)) continue;
                            var e = (XmlElement)n;
                            Color? c = null;
                            var fg = e.GetElementsByTagName("fgColor", S);
                            if (fg.Count > 0)
                            {
                                string rgb = ((XmlElement)fg[0]).GetAttribute("rgb");
                                if (!string.IsNullOrEmpty(rgb)) c = Theme.FromHex(rgb, Color.White);
                            }
                            if (!c.HasValue)
                            {
                                var colors = e.GetElementsByTagName("color", S);
                                if (colors.Count > 0)
                                {
                                    string rgb = ((XmlElement)colors[0]).GetAttribute("rgb");
                                    if (!string.IsNullOrEmpty(rgb)) c = Theme.FromHex(rgb, Color.White);
                                }
                            }
                            _dxfColors.Add(c);
                        }
                    }

                    foreach (XmlNode n in doc.GetElementsByTagName("xf", S))
                    {
                        var e = (XmlElement)n;
                        if (e.ParentNode != null && e.ParentNode.LocalName != "cellXfs") continue;
                        var xf = new XfInfo();
                        int.TryParse(e.GetAttribute("numFmtId"), out xf.NumFmtId);
                        int fi = 0, fli = 0;
                        int.TryParse(e.GetAttribute("fontId"), out fi);
                        int.TryParse(e.GetAttribute("fillId"), out fli);
                        if (fi >= 0 && fi < fonts.Count)
                        {
                            xf.Bold = fonts[fi].Item1;
                            xf.Italic = fonts[fi].Item2;
                            xf.Fg = fonts[fi].Item3;
                        }
                        if (fli >= 0 && fli < fills.Count && fli > 1) xf.Bg = fills[fli];
                        var al = e.GetElementsByTagName("alignment", S);
                        if (al.Count > 0)
                        {
                            string h = ((XmlElement)al[0]).GetAttribute("horizontal");
                            if (h == "center") xf.Align = CellAlign.Center;
                            else if (h == "right") xf.Align = CellAlign.Right;
                        }
                        _xfs.Add(xf);
                    }
                }
                catch { }
            }

            public CellStyle StyleAt(int index)
            {
                var st = new CellStyle();
                if (_xfs.Count == 0) return st;
                if (index < 0 || index >= _xfs.Count) index = 0;
                var xf = _xfs[index];
                st.Bold = xf.Bold;
                st.Italic = xf.Italic;
                st.Fg = xf.Fg;
                st.Bg = xf.Bg;
                st.Align = xf.Align;
                st.NumFmt = MapNumFmt(xf.NumFmtId);
                return st;
            }

            public Color? DxfColor(int index)
            {
                if (index < 0 || index >= _dxfColors.Count) return null;
                return _dxfColors[index];
            }

            private int MapNumFmt(int id)
            {
                switch (id)
                {
                    case 1: case 2: case 3: case 4: return 1;
                    case 9: case 10: return 2;
                    case 44: case 164: return 3;
                    case 14: case 15: case 16: case 17: case 165: return 4;
                }
                string code = _customFmt.ContainsKey(id) ? _customFmt[id] : null;
                if (code != null)
                {
                    if (code.IndexOf('%') >= 0) return 2;
                    if (code.IndexOf('¥') >= 0 || code.IndexOf('$') >= 0) return 3;
                    if (code.IndexOf('y') >= 0 || code.IndexOf('d') >= 0) return 4;
                    if (code.IndexOf('0') >= 0) return 1;
                }
                if (id >= 164) return 1;
                return 0;
            }
        }

        private static void ReadComments(Package pkg, PackagePart sheetPart, SheetModel sh)
        {
            try
            {
                foreach (var rel in sheetPart.GetRelationshipsByType(CommentsRel))
                {
                    var part = pkg.GetPart(PackUriHelper.ResolvePartUri(sheetPart.Uri, rel.TargetUri));
                    if (part == null) continue;
                    var doc = new XmlDocument();
                    using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                    var authors = new List<string>();
                    foreach (XmlNode an in doc.GetElementsByTagName("author", S)) authors.Add(an.InnerText);
                    foreach (XmlNode cn in doc.GetElementsByTagName("comment", S))
                    {
                        var ce = cn as XmlElement;
                        if (ce == null) continue;
                        int r, c;
                        if (!ParseRef(ce.GetAttribute("ref"), out r, out c)) continue;
                        int ai = 0;
                        int.TryParse(ce.GetAttribute("authorId"), out ai);
                        var sb = new StringBuilder();
                        foreach (XmlNode tn in ce.GetElementsByTagName("t", S)) sb.Append(tn.InnerText);
                        sh.Comments.Add(new SheetComment
                        {
                            R = r, C = c, Text = sb.ToString(),
                            Author = ai >= 0 && ai < authors.Count ? authors[ai] : "NOVA"
                        });
                    }
                }
            }
            catch { }
        }

        private static void ReadCharts(Package pkg, PackagePart sheetPart, SheetModel sh)
        {
            try
            {
                foreach (var rel in sheetPart.GetRelationshipsByType(DrawingRel))
                {
                    var drawingPart = pkg.GetPart(PackUriHelper.ResolvePartUri(sheetPart.Uri, rel.TargetUri));
                    if (drawingPart == null) continue;
                    var drels = new Dictionary<string, PackagePart>();
                    foreach (var dr in drawingPart.GetRelationshipsByType(ChartRel))
                    {
                        try { drels[dr.Id] = pkg.GetPart(PackUriHelper.ResolvePartUri(drawingPart.Uri, dr.TargetUri)); }
                        catch { }
                    }
                    var doc = new XmlDocument();
                    using (var s = drawingPart.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);

                    foreach (XmlNode fn in doc.GetElementsByTagName("graphicFrame", Xdr))
                    {
                        string rid = null;
                        foreach (XmlNode cn in ((XmlElement)fn).GetElementsByTagName("chart", C))
                        {
                            var ce = (XmlElement)cn;
                            foreach (XmlAttribute a in ce.Attributes)
                                if (a.LocalName == "id" && a.NamespaceURI == R) rid = a.Value;
                            break;
                        }
                        if (rid == null || !drels.ContainsKey(rid)) continue;
                        var chart = ReadChartPart(drels[rid]);
                        if (chart == null) continue;

                        var anchorEl = fn.ParentNode as XmlElement;
                        var from = anchorEl == null ? null : FirstChild(anchorEl, "from");
                        if (from != null)
                        {
                            chart.AnchorCol = IntChild(from, "col");
                            chart.AnchorRow = IntChild(from, "row");
                        }
                        var ext = anchorEl == null ? null : FirstChild(anchorEl, "ext");
                        if (ext != null)
                        {
                            long cx = LongAttr(ext, "cx"), cy = LongAttr(ext, "cy");
                            if (cx > 0) chart.Width = Math.Max(120, (int)(cx / 9525));
                            if (cy > 0) chart.Height = Math.Max(90, (int)(cy / 9525));
                        }
                        sh.Charts.Add(chart);
                    }
                }
            }
            catch { }
        }

        private static SheetChart ReadChartPart(PackagePart part)
        {
            try
            {
                var doc = new XmlDocument();
                using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
                var chart = new SheetChart();

                var bar = doc.GetElementsByTagName("barChart", C);
                var line = doc.GetElementsByTagName("lineChart", C);
                var pie = doc.GetElementsByTagName("pieChart", C);
                var area = doc.GetElementsByTagName("areaChart", C);
                if (bar.Count > 0)
                {
                    string dir = "";
                    foreach (XmlNode n in ((XmlElement)bar[0]).GetElementsByTagName("barDir", C))
                    { dir = ((XmlElement)n).GetAttribute("val"); break; }
                    chart.Kind = dir == "bar" ? SheetChartKind.Bar : SheetChartKind.Column;
                }
                else if (line.Count > 0) chart.Kind = SheetChartKind.Line;
                else if (pie.Count > 0) chart.Kind = SheetChartKind.Pie;
                else if (area.Count > 0) chart.Kind = SheetChartKind.Area;

                var titles = doc.GetElementsByTagName("title", C);
                if (titles.Count > 0)
                {
                    foreach (XmlNode t in ((XmlElement)titles[0]).GetElementsByTagName("t", A))
                    { chart.Title = t.InnerText; break; }
                }

                var sers = doc.GetElementsByTagName("ser", C);
                if (sers.Count > 0)
                {
                    var ser = (XmlElement)sers[0];
                    var tx = FirstChild(ser, "tx");
                    if (tx != null)
                    {
                        foreach (XmlNode v in tx.GetElementsByTagName("v", C)) break;
                    }
                    string catF = FormulaIn(ser, "cat");
                    string valF = FormulaIn(ser, "val");
                    int r1, c1, r2, c2;
                    if (ParseRangeFormulas(catF, valF, out r1, out c1, out r2, out c2))
                    {
                        chart.R1 = r1; chart.C1 = c1; chart.R2 = r2; chart.C2 = c2;
                    }
                }
                else return null;
                return chart;
            }
            catch { return null; }
        }

        private static string FormulaIn(XmlElement ser, string tag)
        {
            var node = FirstChild(ser, tag);
            if (node == null) return null;
            foreach (XmlNode n in node.GetElementsByTagName("f", C)) return n.InnerText;
            return null;
        }

        private static bool ParseRangeFormulas(string catF, string valF, out int r1, out int c1, out int r2, out int c2)
        {
            r1 = r2 = c1 = c2 = 0;
            string rf = !string.IsNullOrEmpty(valF) ? valF : catF;
            if (string.IsNullOrEmpty(rf)) return false;
            int bang = rf.LastIndexOf('!');
            if (bang >= 0) rf = rf.Substring(bang + 1);
            rf = rf.Replace("$", "");
            string[] parts = rf.Split(':');
            int tr1, tc1, tr2, tc2;
            if (parts.Length == 1)
            {
                if (!ParseRef(parts[0], out tr1, out tc1)) return false;
                tr2 = tr1; tc2 = tc1;
            }
            else
            {
                if (!ParseRef(parts[0], out tr1, out tc1) || !ParseRef(parts[1], out tr2, out tc2)) return false;
            }
            r1 = Math.Min(tr1, tr2); r2 = Math.Max(tr1, tr2);
            c1 = Math.Min(tc1, tc2); c2 = Math.Max(tc1, tc2);
            if (!string.IsNullOrEmpty(catF) && !string.IsNullOrEmpty(valF))
            {
                int br1, bc1, br2, bc2;
                string cf = catF.Substring(catF.LastIndexOf('!') + 1).Replace("$", "");
                string[] cp = cf.Split(':');
                if (cp.Length >= 1 && ParseRef(cp[0], out br1, out bc1))
                {
                    c1 = bc1;
                    if (cp.Length > 1) { ParseRef(cp[1], out br2, out bc2); }
                }
            }
            return true;
        }

        private static XmlElement FirstChild(XmlElement parent, string local)
        {
            foreach (XmlNode n in parent.ChildNodes)
                if (n is XmlElement && n.LocalName == local) return (XmlElement)n;
            return null;
        }

        private static int IntChild(XmlElement parent, string local)
        {
            var e = FirstChild(parent, local);
            int v = 0;
            if (e != null) int.TryParse(e.InnerText, out v);
            return v;
        }

        private static long LongAttr(XmlElement e, string name)
        {
            long v = 0;
            long.TryParse(e.GetAttribute(name), out v);
            return v;
        }

        private static void ReadSheet(Package pkg, PackagePart part, SheetModel sh, List<string> shared, StyleReader styles)
        {
            var doc = new XmlDocument();
            using (var s = part.GetStream(FileMode.Open, FileAccess.Read)) doc.Load(s);
            ReadComments(pkg, part, sh);
            ReadCharts(pkg, part, sh);

            var panes = doc.GetElementsByTagName("pane", S);
            if (panes.Count > 0)
            {
                var pane = (XmlElement)panes[0];
                if (pane.GetAttribute("state") == "frozen")
                {
                    int.TryParse(pane.GetAttribute("xSplit"), out sh.FreezeCols);
                    int.TryParse(pane.GetAttribute("ySplit"), out sh.FreezeRows);
                }
            }

            var afEls = doc.GetElementsByTagName("autoFilter", S);
            if (afEls.Count > 0)
            {
                var af = (XmlElement)afEls[0];
                string afRef = af.GetAttribute("ref");
                string[] apr = afRef.Split(':');
                int ar1, ac1, ar2, ac2;
                if (apr.Length == 2 && ParseRef(apr[0], out ar1, out ac1) && ParseRef(apr[1], out ar2, out ac2))
                {
                    var f = new SheetFilter
                    {
                        R1 = Math.Min(ar1, ar2), C1 = Math.Min(ac1, ac2),
                        R2 = Math.Max(ar1, ar2), C2 = Math.Max(ac1, ac2)
                    };
                    var fc = af.GetElementsByTagName("filterColumn", S);
                    f.Column = f.C1;
                    if (fc.Count > 0)
                    {
                        int colId = 0;
                        int.TryParse(((XmlElement)fc[0]).GetAttribute("colId"), out colId);
                        f.Column = Math.Min(f.C2, f.C1 + colId);
                        foreach (XmlNode fn in ((XmlElement)fc[0]).GetElementsByTagName("filter", S))
                        {
                            if (!(fn is XmlElement)) continue;
                            f.Allowed.Add(((XmlElement)fn).GetAttribute("val") ?? "");
                        }
                    }
                    if (f.Allowed.Count > 0) sh.Filter = f;
                }
            }

            var mergeEls = doc.GetElementsByTagName("mergeCell", S);
            foreach (XmlNode mn in mergeEls)
            {
                if (!(mn is XmlElement)) continue;
                string cref = ((XmlElement)mn).GetAttribute("ref");
                var parts = cref.Split(':');
                if (parts.Length != 2) continue;
                int r1, c1, r2, c2;
                if (ParseRef(parts[0], out r1, out c1) && ParseRef(parts[1], out r2, out c2))
                    sh.Merges.Add(new MergeRange { R1 = Math.Min(r1, r2), C1 = Math.Min(c1, c2), R2 = Math.Max(r1, r2), C2 = Math.Max(c1, c2) });
            }

            var cfEls = doc.GetElementsByTagName("conditionalFormatting", S);
            foreach (XmlNode cfn in cfEls)
            {
                if (!(cfn is XmlElement)) continue;
                var cfe = (XmlElement)cfn;
                string sqref = cfe.GetAttribute("sqref");
                foreach (XmlNode rn in cfe.GetElementsByTagName("cfRule", S))
                {
                    if (!(rn is XmlElement)) continue;
                    var ruleEl = (XmlElement)rn;
                    var rule = new SheetConditional();
                    string type = ruleEl.GetAttribute("type");
                    string op = ruleEl.GetAttribute("operator");
                    int dxf = -1;
                    int.TryParse(ruleEl.GetAttribute("dxfId"), out dxf);
                    var color = styles.DxfColor(dxf);
                    rule.Color = color.HasValue ? color.Value : Color.FromArgb(255, 255, 199, 206);

                    if (type == "colorScale") rule.Kind = CondFmtKind.ColorScale;
                    else if (type == "dataBar")
                    {
                        rule.Kind = CondFmtKind.DataBar;
                        var colors = ruleEl.GetElementsByTagName("color", S);
                        if (colors.Count > 0)
                        {
                            string rgb = ((XmlElement)colors[0]).GetAttribute("rgb");
                            if (!string.IsNullOrEmpty(rgb)) rule.Color = Theme.FromHex(rgb, Theme.Accent);
                        }
                    }
                    else if (type == "containsText") { rule.Kind = CondFmtKind.ContainsText; rule.Text = ruleEl.GetAttribute("text"); }
                    else if (type == "duplicateValues") rule.Kind = CondFmtKind.Duplicate;
                    else if (type == "cellIs")
                    {
                        if (op == "lessThan") rule.Kind = CondFmtKind.Less;
                        else if (op == "equal") rule.Kind = CondFmtKind.Equal;
                        else if (op == "between") rule.Kind = CondFmtKind.Between;
                        else rule.Kind = CondFmtKind.Greater;
                    }
                    else continue;

                    var fs = ruleEl.GetElementsByTagName("formula", S);
                    if (fs.Count > 0) double.TryParse(((XmlElement)fs[0]).InnerText, NumberStyles.Any, CultureInfo.InvariantCulture, out rule.Value1);
                    if (fs.Count > 1) double.TryParse(((XmlElement)fs[1]).InnerText, NumberStyles.Any, CultureInfo.InvariantCulture, out rule.Value2);

                    foreach (string sqrefPart in sqref.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        string[] two = sqrefPart.Split(':');
                        int r1, c1, r2, c2;
                        if (two.Length == 1)
                        {
                            if (!ParseRef(two[0], out r1, out c1)) continue;
                            r2 = r1; c2 = c1;
                        }
                        else if (two.Length == 2)
                        {
                            if (!ParseRef(two[0], out r1, out c1) || !ParseRef(two[1], out r2, out c2)) continue;
                        }
                        else continue;
                        var copy = new SheetConditional
                        {
                            Kind = rule.Kind, Value1 = rule.Value1, Value2 = rule.Value2,
                            Text = rule.Text, Color = rule.Color
                        };
                        copy.R1 = Math.Min(r1, r2); copy.C1 = Math.Min(c1, c2);
                        copy.R2 = Math.Max(r1, r2); copy.C2 = Math.Max(c1, c2);
                        sh.Conditionals.Add(copy);
                    }
                }
            }

            var validationEls = doc.GetElementsByTagName("dataValidation", S);
            foreach (XmlNode vn in validationEls)
            {
                if (!(vn is XmlElement)) continue;
                var ve = (XmlElement)vn;
                string type = ve.GetAttribute("type");
                ValidationKind kind;
                switch (type)
                {
                    case "whole": kind = ValidationKind.Whole; break;
                    case "decimal": kind = ValidationKind.Decimal; break;
                    case "date": kind = ValidationKind.Date; break;
                    case "textLength": kind = ValidationKind.TextLength; break;
                    case "custom": kind = ValidationKind.Custom; break;
                    default: kind = ValidationKind.List; break;
                }
                ValidationOp op;
                switch (ve.GetAttribute("operator"))
                {
                    case "notBetween": op = ValidationOp.NotBetween; break;
                    case "greaterThan": op = ValidationOp.Greater; break;
                    case "lessThan": op = ValidationOp.Less; break;
                    case "equal": op = ValidationOp.Equal; break;
                    case "notEqual": op = ValidationOp.NotEqual; break;
                    default: op = ValidationOp.Between; break;
                }
                var fEls = ve.GetElementsByTagName("formula1", S);
                if (fEls.Count == 0) continue;
                string formula = ((XmlElement)fEls[0]).InnerText.Trim();
                if (formula.StartsWith("\"") && formula.EndsWith("\"") && formula.Length >= 2)
                    formula = formula.Substring(1, formula.Length - 2).Replace("\"\"", "\"");
                string formula2 = "";
                var f2Els = ve.GetElementsByTagName("formula2", S);
                if (f2Els.Count > 0) formula2 = ((XmlElement)f2Els[0]).InnerText.Trim();
                var opts = new List<string>();
                if (kind == ValidationKind.List)
                {
                    foreach (string raw in formula.Split(','))
                        if (raw.Trim().Length > 0) opts.Add(raw.Trim());
                    if (opts.Count == 0) continue;
                }
                if (kind == ValidationKind.Date)
                {
                    double d;
                    if (double.TryParse(formula, NumberStyles.Any, CultureInfo.InvariantCulture, out d) && d > 1)
                        formula = DateTime.FromOADate(d).ToString("yyyy-MM-dd");
                    if (double.TryParse(formula2, NumberStyles.Any, CultureInfo.InvariantCulture, out d) && d > 1)
                        formula2 = DateTime.FromOADate(d).ToString("yyyy-MM-dd");
                }
                foreach (string sqrefPart in ve.GetAttribute("sqref").Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string[] two = sqrefPart.Split(':');
                    int r1, c1, r2, c2;
                    if (two.Length == 1)
                    {
                        if (!ParseRef(two[0], out r1, out c1)) continue;
                        r2 = r1; c2 = c1;
                    }
                    else if (two.Length == 2)
                    {
                        if (!ParseRef(two[0], out r1, out c1) || !ParseRef(two[1], out r2, out c2)) continue;
                    }
                    else continue;
                    sh.Validations.Add(new SheetValidation
                    {
                        R1 = Math.Min(r1, r2), C1 = Math.Min(c1, c2), R2 = Math.Max(r1, r2), C2 = Math.Max(c1, c2),
                        Kind = kind, Op = op, Value1 = formula, Value2 = formula2,
                        Options = new List<string>(opts)
                    });
                }
            }

            var rows = doc.GetElementsByTagName("row", S);
            int fallbackRow = 0;
            foreach (XmlNode rn in rows)
            {
                if (!(rn is XmlElement)) continue;
                var rowEl = (XmlElement)rn;
                int rowIndex;
                if (!int.TryParse(rowEl.GetAttribute("r"), out rowIndex)) rowIndex = fallbackRow + 1;
                fallbackRow = rowIndex;
                rowIndex--;

                int fallbackCol = 0;
                foreach (XmlNode cn in rowEl.ChildNodes)
                {
                    if (!(cn is XmlElement)) continue;
                    var cellEl = (XmlElement)cn;
                    if (cellEl.LocalName != "c") continue;

                    string reference = cellEl.GetAttribute("r");
                    int colIndex = fallbackCol;
                    if (!string.IsNullOrEmpty(reference))
                    {
                        string letters = "";
                        foreach (char ch in reference)
                        {
                            if (char.IsLetter(ch)) letters += ch;
                            else break;
                        }
                        colIndex = SheetUtil.ColumnIndex(letters);
                    }
                    fallbackCol = colIndex + 1;
                    if (colIndex < 0) colIndex = 0;

                    string type = cellEl.GetAttribute("t");
                    int styleIndex = 0;
                    int.TryParse(cellEl.GetAttribute("s"), out styleIndex);

                    string raw = "";
                    var fEls = cellEl.GetElementsByTagName("f", S);
                    if (fEls.Count > 0)
                    {
                        raw = "=" + ((XmlElement)fEls[0]).InnerText;
                    }
                    else
                    {
                        var vEls = cellEl.GetElementsByTagName("v", S);
                        string v = vEls.Count > 0 ? ((XmlElement)vEls[0]).InnerText : "";
                        if (type == "s")
                        {
                            int idx;
                            if (int.TryParse(v, out idx) && idx >= 0 && idx < shared.Count) raw = shared[idx];
                        }
                        else if (type == "inlineStr")
                        {
                            raw = cellEl.InnerText;
                        }
                        else if (type == "b")
                        {
                            raw = v == "1" ? "TRUE" : "FALSE";
                        }
                        else raw = v;
                    }

                    if (raw.Length == 0 && styleIndex == 0) continue;
                    var cell = sh.Get(rowIndex, colIndex, true);
                    cell.Raw = raw;
                    cell.Style = styles.StyleAt(styleIndex);
                }
            }
        }

        private static bool ParseRef(string s, out int row, out int col)
        {
            row = -1; col = -1;
            if (string.IsNullOrEmpty(s)) return false;
            string letters = "";
            string digits = "";
            foreach (char c in s)
            {
                if (char.IsLetter(c)) letters += c;
                else if (char.IsDigit(c)) digits += c;
            }
            col = SheetUtil.ColumnIndex(letters);
            if (col < 0 || !int.TryParse(digits, out row)) return false;
            row--;
            return row >= 0;
        }
    }
}


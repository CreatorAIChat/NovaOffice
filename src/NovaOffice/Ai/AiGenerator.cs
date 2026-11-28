using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

namespace NovaOffice.Ai
{
    public enum AiOutputKind { Doc, Sheet, Slide }

    public class AiGenerated
    {
        public AiOutputKind Kind;
        public string Title;
        public string Summary;
        public byte[] Bytes;
    }

    /// <summary>把自然语言需求变成 NOVA 原生文档模型，再交给现有 OOXML 引擎落盘。</summary>
    public static class AiGenerator
    {
        public static AiGenerated Generate(AiSettings settings, string requirement, AiOutputKind kind, Action<string> progress)
        {
            string titleHint = TitleFromRequirement(requirement);
            if (progress != null) progress("正在连接 " + (settings.IsLocal ? "本地模型" : "云端 API") + " · " + settings.Model);

            string system = BuildSystemPrompt(kind);
            string user = BuildUserPrompt(requirement, kind);
            string raw = AiClient.Chat(settings, system, user, kind == AiOutputKind.Slide ? 5000 : 4096, 0.65);
            if (progress != null) progress("模型已返回，正在解析结构");

            if (kind == AiOutputKind.Doc) return BuildDoc(raw, titleHint, progress);
            if (kind == AiOutputKind.Sheet) return BuildSheet(raw, titleHint, progress);
            return BuildSlide(raw, titleHint, progress);
        }

        private static string BuildSystemPrompt(AiOutputKind kind)
        {
            string type = kind == AiOutputKind.Doc ? "文字文档" : (kind == AiOutputKind.Sheet ? "电子表格" : "演示文稿");
            return "你是 NOVA OFFICE 的" + type + "生成引擎。\n" +
                   "只输出一个合法 JSON 对象，禁止 Markdown 代码块、禁止解释文字、禁止 JSON 前后缀。\n" +
                   "内容使用简体中文，商务、干净、信息密度高；不确定的数据用合理示例值，不要编造真实来源。\n" +
                   "字符串内如需换行使用 \\n。";
        }

        private static string BuildUserPrompt(string requirement, AiOutputKind kind)
        {
            string req = (requirement ?? "").Trim();
            if (req.Length > 4000) req = req.Substring(0, 4000);
            if (kind == AiOutputKind.Doc)
            {
                return "用户需求：\n" + req + "\n\n" +
                       "请输出以下 JSON：\n" +
                       "{\"title\":\"文档标题\",\"subtitle\":\"一句话副标题\",\"sections\":[{\"heading\":\"章节标题\",\"paragraphs\":[\"正文段落1\",\"正文段落2\"],\"bullets\":[\"要点1\",\"要点2\"]}]}\n" +
                       "要求：3-6 个章节；每章 1-3 段正文，可选 2-5 个要点；标题精炼，正文可直接放入正式文档。";
            }
            if (kind == AiOutputKind.Sheet)
            {
                return "用户需求：\n" + req + "\n\n" +
                       "请输出以下 JSON：\n" +
                       "{\"title\":\"表格标题\",\"sheet_name\":\"工作表名\",\"headers\":[\"列1\",\"列2\",\"列3\"],\"rows\":[[\"值1\",\"值2\",\"值3\"]],\"notes\":[\"备注\"]}\n" +
                       "要求：3-8 列，6-15 行数据；数值列使用纯数字字符串；需要计算时可在单元格写 =SUM(...) 等公式；sheet_name 不超过 20 字。";
            }
            return "用户需求：\n" + req + "\n\n" +
                   "请输出以下 JSON：\n" +
                   "{\"title\":\"演示标题\",\"subtitle\":\"副标题\",\"slides\":[{\"title\":\"页标题\",\"bullets\":[\"要点1\",\"要点2\",\"要点3\"]}]}\n" +
                   "要求：生成 1 个封面 + 6-9 个内容页；每页 3-5 个短要点，单条不超过 42 字；不要重复封面标题。";
        }

        private static Dictionary<string, object> ParseObject(string raw, bool required)
        {
            try
            {
                var root = AiJson.Obj(AiJson.Parse(AiJson.ExtractObject(raw)));
                if (root == null) throw new FormatException("不是 JSON 对象");
                return root;
            }
            catch
            {
                if (required) throw new AiException("模型没有返回可解析的 JSON。请重试，或换一个更遵循格式的模型。");
                return null;
            }
        }

        // ---------------- 文字文档 ----------------

        private static AiGenerated BuildDoc(string raw, string titleHint, Action<string> progress)
        {
            var root = ParseObject(raw, false);
            var model = new DocModel();
            string title = root == null ? titleHint : Clean(AiJson.Str(root, "title", titleHint));
            if (string.IsNullOrWhiteSpace(title)) title = titleHint;
            model.Title = title;

            AddPara(model, title, 20f, true, HAlign.Center, Theme.Ink, 6f);
            string subtitle = root == null ? "" : Clean(AiJson.Str(root, "subtitle"));
            if (!string.IsNullOrEmpty(subtitle))
                AddPara(model, subtitle, 10f, false, HAlign.Center, Color.FromArgb(120, 126, 136), 16f);

            int sections = 0;
            if (root != null)
            {
                foreach (var sec in AiJson.Objects(root, "sections"))
                {
                    string heading = Clean(AiJson.Str(sec, "heading"));
                    if (!string.IsNullOrEmpty(heading))
                    {
                        AddPara(model, heading, 14f, true, HAlign.Left, Theme.AccentDark, 5f);
                        sections++;
                    }
                    foreach (string p in AiJson.Strings(sec, "paragraphs"))
                    {
                        string txt = Clean(p);
                        if (!string.IsNullOrEmpty(txt)) AddPara(model, txt, 11f, false, HAlign.Left, Theme.Text, 8f);
                    }
                    foreach (string b in AiJson.Strings(sec, "bullets"))
                    {
                        string txt = Clean(b);
                        if (!string.IsNullOrEmpty(txt))
                        {
                            var dp = AddPara(model, txt, 11f, false, HAlign.Left, Theme.Text, 3f);
                            dp.Bullet = true;
                        }
                    }
                }
            }

            if (sections == 0 && root == null)
            {
                // 非 JSON 输出兜底：按空行拆段，仍然生成可用文档
                string[] blocks = raw.Replace("\r\n", "\n").Split(new[] { "\n\n" }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string block in blocks)
                {
                    string t = block.Trim();
                    if (t.Length == 0) continue;
                    if (t.StartsWith("#"))
                    {
                        t = t.TrimStart('#').Trim();
                        AddPara(model, t, 14f, true, HAlign.Left, Theme.AccentDark, 5f);
                    }
                    else AddPara(model, t, 11f, false, HAlign.Left, Theme.Text, 8f);
                }
            }

            if (model.Paras.Count <= 1)
                AddPara(model, "模型未返回正文，请调整需求后重试。", 11f, false, HAlign.Left, Theme.Text, 8f);

            model.Normalize();
            byte[] bytes = DocxIO.ToBytes(model);
            if (progress != null) progress("已生成文字文档 · " + model.Paras.Count + " 段");
            return new AiGenerated
            {
                Kind = AiOutputKind.Doc, Title = title, Bytes = bytes,
                Summary = "文字文档 · " + model.Paras.Count + " 段 · " + model.CharCount + " 字"
            };
        }

        private static DPara AddPara(DocModel model, string text, float size, bool bold, HAlign align, Color color, float after)
        {
            var p = new DPara { Align = align, SpaceAfter = after };
            p.Runs.Add(new DRun { Text = text, Size = size, Bold = bold, Color = color, Font = Theme.UiFamily });
            model.Paras.Add(p);
            return p;
        }

        // ---------------- 电子表格 ----------------

        private static AiGenerated BuildSheet(string raw, string titleHint, Action<string> progress)
        {
            var root = ParseObject(raw, true);
            string title = Clean(AiJson.Str(root, "title", titleHint));
            if (string.IsNullOrWhiteSpace(title)) title = titleHint;
            string sheetName = Clean(AiJson.Str(root, "sheet_name", title));
            sheetName = SafeSheetName(sheetName);

            string[] headers = AiJson.Strings(root, "headers");
            var rows = new List<string[]>();
            var arr = AiJson.Arr(root.ContainsKey("rows") ? root["rows"] : null);
            if (arr != null)
            {
                foreach (var r in arr)
                {
                    var ra = AiJson.Arr(r);
                    if (ra == null) continue;
                    var cells = new List<string>();
                    foreach (var c in ra)
                    {
                        if (c == null) cells.Add("");
                        else if (c is string) cells.Add((string)c);
                        else if (c is double) cells.Add(((double)c).ToString("0.##", CultureInfo.InvariantCulture));
                        else if (c is bool) cells.Add(((bool)c) ? "TRUE" : "FALSE");
                    }
                    rows.Add(cells.ToArray());
                }
            }
            int cols = headers.Length;
            foreach (var r in rows) cols = Math.Max(cols, r.Length);
            if (cols == 0) throw new AiException("模型返回的表格没有列");
            if (cols > 24) cols = 24;
            if (rows.Count > 200) rows.RemoveRange(200, rows.Count - 200);

            var wb = Workbook.CreateEmpty();
            var sh = wb.Current;
            sh.Name = sheetName;

            if (headers.Length < cols)
            {
                var expanded = new string[cols];
                for (int i = 0; i < cols; i++) expanded[i] = i < headers.Length ? headers[i] : "列" + (i + 1);
                headers = expanded;
            }

            sh.SetRaw(0, 0, title);
            sh.MergeCells(0, 0, 0, cols - 1);
            var ts = sh.StyleAt(0, 0, true);
            ts.Bold = true;
            ts.Bg = Color.FromArgb(226, 250, 242);

            for (int c = 0; c < cols; c++)
            {
                sh.SetRaw(1, c, headers[c]);
                var hs = sh.StyleAt(1, c, true);
                hs.Bold = true;
                hs.Bg = Color.FromArgb(238, 242, 247);
                hs.Align = CellAlign.Center;
            }

            for (int r = 0; r < rows.Count; r++)
                for (int c = 0; c < cols && c < rows[r].Length; c++)
                    sh.SetRaw(r + 2, c, rows[r][c]);

            if (rows.Count > 0)
            {
                sh.FreezeRows = 2;
                // 数值列右对齐，让数据更像真实报表
                for (int c = 0; c < cols; c++)
                {
                    bool allNumber = true;
                    for (int r = 0; r < rows.Count; r++)
                    {
                        string v = c < rows[r].Length ? rows[r][c] : "";
                        if (v.Length == 0) continue;
                        if (v.StartsWith("=")) continue;
                        double d;
                        if (!double.TryParse(v, out d)) { allNumber = false; break; }
                    }
                    if (!allNumber) continue;
                    for (int r = 0; r < rows.Count; r++)
                        sh.StyleAt(r + 2, c, true).Align = CellAlign.Right;
                }
            }

            int noteRow = rows.Count + 3;
            int ni = 0;
            foreach (string note in AiJson.Strings(root, "notes"))
            {
                string n = Clean(note);
                if (n.Length == 0) continue;
                sh.SetRaw(noteRow + ni, 0, "· " + n);
                ni++;
            }

            byte[] bytes = XlsxIO.ToBytes(wb);
            if (progress != null) progress("已生成电子表格 · " + rows.Count + " 行 × " + cols + " 列");
            return new AiGenerated
            {
                Kind = AiOutputKind.Sheet, Title = title, Bytes = bytes,
                Summary = "电子表格 · " + rows.Count + " 行 × " + cols + " 列"
            };
        }

        private static string SafeSheetName(string name)
        {
            name = (name ?? "").Trim();
            if (name.Length == 0) name = "AI 数据";
            foreach (char c in new[] { ':', '\\', '/', '?', '*', '[', ']' })
                name = name.Replace(c, ' ');
            name = name.Trim();
            if (name.Length == 0) name = "AI 数据";
            if (name.Length > 20) name = name.Substring(0, 20);
            return name;
        }

        // ---------------- 演示文稿 --------------

        private static AiGenerated BuildSlide(string raw, string titleHint, Action<string> progress)
        {
            var root = ParseObject(raw, true);
            string title = Clean(AiJson.Str(root, "title", titleHint));
            if (string.IsNullOrWhiteSpace(title)) title = titleHint;
            string subtitle = Clean(AiJson.Str(root, "subtitle", "NOVA OFFICE · AI 创作"));

            var deck = new Deck();
            var cover = new SlidePage { Bg = Color.FromArgb(250, 251, 252) };
            cover.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 0, Y = 0, W = 10, H = 720, Fill = Theme.Accent, Line = Color.Transparent });
            cover.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 116, W = 900, H = 40, Text = "NOVA OFFICE · AI PRESENTATION", FontSize = 14, Bold = true, Color = Theme.AccentDark });
            cover.Elements.Add(new ShEle { Kind = ShKind.Text, X = 90, Y = 200, W = 1100, H = 200, Text = title, FontSize = 52, Bold = true, Color = Theme.Ink });
            cover.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 96, Y = 418, W = 140, H = 6, Fill = Theme.Accent, Line = Color.Transparent });
            cover.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 452, W = 900, H = 70, Text = subtitle, FontSize = 22, Color = Color.FromArgb(110, 116, 126) });
            cover.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 640, W = 800, H = 30, Text = "生成于 NOVA OFFICE · 可继续编辑", FontSize = 13, Color = Color.FromArgb(150, 156, 166) });
            deck.Pages.Add(cover);

            var slides = AiJson.Objects(root, "slides");
            if (slides.Count > 10) slides.RemoveRange(10, slides.Count - 10);
            for (int i = 0; i < slides.Count; i++)
            {
                var sec = slides[i];
                string st = Clean(AiJson.Str(sec, "title"));
                if (st.Length == 0) st = "第 " + (i + 1) + " 部分";
                string[] bullets = AiJson.Strings(sec, "bullets");
                if (bullets.Length > 6) { var cut = new string[6]; Array.Copy(bullets, cut, 6); bullets = cut; }

                var page = new SlidePage { Bg = Color.White };
                page.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 0, Y = 0, W = 12, H = 720, Fill = Theme.Accent, Line = Color.Transparent });
                page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 76, Y = 48, W = 120, H = 26, Text = (i + 1).ToString("00"), FontSize = 14, Bold = true, Color = Theme.AccentDark });
                page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 76, Y = 88, W = 1080, H = 80, Text = st, FontSize = 36, Bold = true, Color = Theme.Ink });
                page.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 78, Y = 168, W = 98, H = 4, Fill = Theme.Accent, Line = Color.Transparent });

                float startY = 210;
                float step = bullets.Length > 4 ? 78 : 96;
                float fs = bullets.Length > 4 ? 19 : 21;
                for (int b = 0; b < bullets.Length; b++)
                {
                    string txt = Clean(bullets[b]);
                    if (txt.Length == 0) continue;
                    page.Elements.Add(new ShEle
                    {
                        Kind = ShKind.Text, X = 80, Y = startY + b * step, W = 1070, H = step - 12,
                        Text = "•  " + txt, FontSize = fs, Color = Color.FromArgb(42, 47, 56), Align = ShAlign.Left
                    });
                }
                page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 76, Y = 654, W = 860, H = 24, Text = "NOVA OFFICE · AI 创作", FontSize = 12, Color = Color.FromArgb(158, 164, 174) });
                page.Elements.Add(new ShEle { Kind = ShKind.Text, X = 1080, Y = 654, W = 120, H = 24, Text = (i + 2) + " / " + (slides.Count + 1), FontSize = 12, Color = Color.FromArgb(158, 164, 174), Align = ShAlign.Right });
                deck.Pages.Add(page);
            }

            var end = new SlidePage { Bg = Color.FromArgb(250, 251, 252) };
            end.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 0, Y = 0, W = 12, H = 720, Fill = Theme.Accent, Line = Color.Transparent });
            end.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 250, W = 1000, H = 90, Text = "谢谢观看", FontSize = 44, Bold = true, Color = Theme.Ink });
            end.Elements.Add(new ShEle { Kind = ShKind.Rect, X = 98, Y = 356, W = 120, H = 5, Fill = Theme.Accent, Line = Color.Transparent });
            end.Elements.Add(new ShEle { Kind = ShKind.Text, X = 96, Y = 382, W = 900, H = 60, Text = title, FontSize = 20, Color = Color.FromArgb(110, 116, 126) });
            deck.Pages.Add(end);
            deck.Active = 0;

            byte[] bytes = PptxIO.ToBytes(deck);
            if (progress != null) progress("已生成演示文稿 · " + deck.Pages.Count + " 页");
            return new AiGenerated
            {
                Kind = AiOutputKind.Slide, Title = title, Bytes = bytes,
                Summary = "演示文稿 · " + deck.Pages.Count + " 页"
            };
        }

        private static string Clean(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace("\r\n", "\n").Replace('\r', '\n').Trim();
            while (s.Contains("\n\n\n")) s = s.Replace("\n\n\n", "\n\n");
            return s;
        }

        private static string TitleFromRequirement(string requirement)
        {
            string t = (requirement ?? "").Trim();
            if (t.Length == 0) return "AI 生成文档";
            int cut = t.IndexOfAny(new[] { '\n', '。', '；', ';', '，' });
            if (cut > 2) t = t.Substring(0, cut);
            t = t.Trim();
            if (t.Length > 28) t = t.Substring(0, 28);
            return t.Length == 0 ? "AI 生成文档" : t;
        }
    }
}

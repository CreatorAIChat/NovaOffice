using System;
using System.Collections.Generic;
using System.Drawing;
using NovaOffice.Core;

namespace NovaOffice.Doc
{
    public enum HAlign { Left, Center, Right, Justify }
    public enum RevisionKind { None, Insert, Delete }

    public static class DocFonts
    {
        private static readonly Dictionary<string, Font> Cache = new Dictionary<string, Font>();

        public static Font Get(string family, float size, FontStyle style)
        {
            if (string.IsNullOrWhiteSpace(family)) family = Theme.UiFamily;
            string key = family + "|" + size.ToString("0.##") + "|" + (int)style;
            Font f;
            if (!Cache.TryGetValue(key, out f))
            {
                try { f = new Font(family, size, style, GraphicsUnit.Point); }
                catch { f = new Font(Theme.UiFamily, size, style, GraphicsUnit.Point); }
                Cache[key] = f;
            }
            return f;
        }
    }

    public class DRun
    {
        public string Text = "";
        public bool Bold, Italic, Underline, Strike;
        public float Size = 11f;
        public string Font = Theme.UiFamily;
        public Color Color = Color.FromArgb(24, 26, 30);
        public Color Highlight = Color.Transparent;
        public RevisionKind Revision = RevisionKind.None;

        public DRun Clone()
        {
            return new DRun
            {
                Text = Text,
                Bold = Bold,
                Italic = Italic,
                Underline = Underline,
                Strike = Strike,
                Size = Size,
                Font = Font,
                Color = Color,
                Highlight = Highlight,
                Revision = Revision
            };
        }

        public FontStyle Style
        {
            get
            {
                FontStyle s = FontStyle.Regular;
                if (Bold) s |= FontStyle.Bold;
                if (Italic) s |= FontStyle.Italic;
                if (Strike) s |= FontStyle.Strikeout;
                if (Underline) s |= FontStyle.Underline;
                return s;
            }
        }

        public Font GetFont()
        {
            return DocFonts.Get(Font, Size, Style);
        }
    }

    public class DImage
    {
        public byte[] Data = new byte[0];
        public int PixelW = 1;
        public int PixelH = 1;
        public string Ext = "png";

        public DImage Clone()
        {
            return new DImage { Data = Data, PixelW = PixelW, PixelH = PixelH, Ext = Ext };
        }
    }

    public class DPara
    {
        public List<DRun> Runs = new List<DRun>();
        public HAlign Align = HAlign.Left;
        public bool Bullet;
        public float SpaceAfter = 8f;
        public DTable Table;
        public DImage Image;
        public string StyleName = "正文";
        public bool SectionBreak;
        public bool PageBreakBefore;

        public bool IsTable { get { return Table != null; } }

        public string Text
        {
            get
            {
                if (Runs.Count == 0) return "";
                var sb = new System.Text.StringBuilder();
                foreach (var r in Runs) sb.Append(r.Text);
                return sb.ToString();
            }
        }

        public float MaxSize
        {
            get
            {
                float m = 11f;
                foreach (var r in Runs) if (r.Text.Length > 0 && r.Size > m) m = r.Size;
                return m;
            }
        }

        public void EnsureRun()
        {
            if (Runs.Count == 0) Runs.Add(new DRun { Text = "" });
        }

        public DPara Clone()
        {
            var p = new DPara { Align = Align, Bullet = Bullet, SpaceAfter = SpaceAfter, Table = Table == null ? null : Table.Clone(), Image = Image == null ? null : Image.Clone(), StyleName = StyleName, SectionBreak = SectionBreak, PageBreakBefore = PageBreakBefore };
            foreach (var r in Runs) p.Runs.Add(r.Clone());
            return p;
        }
    }

    public struct DPos
    {
        public int P;
        public int R;
        public int C;

        public DPos(int p, int r, int c) { P = p; R = r; C = c; }
    }

    /// <summary>Word 批注：锚定到段落范围，随 DOCX comments.xml 保存。</summary>
    public class DComment
    {
        public int Id;
        public int P1;
        public int P2;
        public string Author = "NOVA";
        public string Text = "";
        public DateTime Date = DateTime.Now;
    }

    /// <summary>段落样式：名称 + 字体/字号/颜色/段后距，随 styles.xml 保存。</summary>
    public class DocStyle
    {
        public string Id = "NOVA1";
        public string Name = "正文";
        public string Font = Theme.UiFamily;
        public float Size = 11f;
        public bool Bold, Italic;
        public Color Color = Color.FromArgb(24, 26, 30);
        public float SpaceAfter = 8f;
        public HAlign Align = HAlign.Left;

        public DocStyle Clone()
        {
            return new DocStyle { Id = Id, Name = Name, Font = Font, Size = Size, Bold = Bold, Italic = Italic, Color = Color, SpaceAfter = SpaceAfter, Align = Align };
        }
    }

    /// <summary>节：分节符之后的页面设置与独立页眉页脚。</summary>
    public class DocSection
    {
        public bool Landscape;
        public string HeaderText = "";
        public string FooterText = "";
        public bool PageNumbers;

        public DocSection Clone()
        {
            return new DocSection { Landscape = Landscape, HeaderText = HeaderText, FooterText = FooterText, PageNumbers = PageNumbers };
        }
    }

    /// <summary>文字文档模型：段落 + 字符块，带全部编辑原语。</summary>
    public class DocModel
    {
        public string Title = "未命名文档";
        public List<DPara> Paras = new List<DPara>();
        public List<DComment> Comments = new List<DComment>();
        public List<DocStyle> Styles = new List<DocStyle>();
        public List<DocSection> Sections = new List<DocSection>();
        public int Version;

        public string HeaderText
        {
            get { return Sections.Count == 0 ? "" : Sections[0].HeaderText; }
            set { if (Sections.Count > 0) Sections[0].HeaderText = value ?? ""; }
        }

        public string FooterText
        {
            get { return Sections.Count == 0 ? "" : Sections[0].FooterText; }
            set { if (Sections.Count > 0) Sections[0].FooterText = value ?? ""; }
        }

        public bool PageNumbers
        {
            get { return Sections.Count > 0 && Sections[0].PageNumbers; }
            set { if (Sections.Count > 0) Sections[0].PageNumbers = value; }
        }

        public static List<DocStyle> DefaultStyles()
        {
            var list = new List<DocStyle>();
            list.Add(new DocStyle { Id = "NOVA1", Name = "正文", Size = 11f, SpaceAfter = 8f });
            list.Add(new DocStyle { Id = "NOVA2", Name = "标题 1", Size = 22f, Bold = true, SpaceAfter = 14f, Color = Color.FromArgb(18, 20, 24) });
            list.Add(new DocStyle { Id = "NOVA3", Name = "标题 2", Size = 16f, Bold = true, SpaceAfter = 10f, Color = Color.FromArgb(34, 38, 46) });
            list.Add(new DocStyle { Id = "NOVA4", Name = "标题 3", Size = 13f, Bold = true, SpaceAfter = 8f, Color = Color.FromArgb(58, 64, 74) });
            list.Add(new DocStyle { Id = "NOVA5", Name = "引用", Font = "Georgia", Size = 11f, Italic = true, SpaceAfter = 10f, Color = Color.FromArgb(96, 102, 112) });
            list.Add(new DocStyle { Id = "NOVA6", Name = "代码", Font = "Consolas", Size = 10f, SpaceAfter = 6f, Color = Color.FromArgb(40, 44, 52) });
            list.Add(new DocStyle { Id = "NOVA7", Name = "目录标题", Size = 18f, Bold = true, SpaceAfter = 12f, Color = Color.FromArgb(24, 26, 30) });
            list.Add(new DocStyle { Id = "NOVA8", Name = "目录 1", Size = 11f, SpaceAfter = 6f, Color = Color.FromArgb(40, 44, 52) });
            list.Add(new DocStyle { Id = "NOVA9", Name = "目录 2", Size = 10.5f, SpaceAfter = 5f, Color = Color.FromArgb(70, 76, 86) });
            list.Add(new DocStyle { Id = "NOVA10", Name = "目录 3", Size = 10f, SpaceAfter = 4f, Color = Color.FromArgb(96, 102, 112) });
            return list;
        }

        public static DocModel CreateBlank()
        {
            var m = new DocModel();
            m.Styles = DefaultStyles();
            m.Sections.Add(new DocSection());
            var p = new DPara();
            p.Runs.Add(new DRun { Text = "" });
            m.Paras.Add(p);
            return m;
        }

        public DocStyle StyleByName(string name)
        {
            foreach (var s in Styles) if (string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) return s;
            return Styles.Count > 0 ? Styles[0] : null;
        }

        public int SectionIndexAt(int paraIndex)
        {
            int idx = 0;
            for (int i = 0; i < paraIndex && i < Paras.Count; i++) if (Paras[i].SectionBreak) idx++;
            if (Sections.Count == 0) Sections.Add(new DocSection());
            return Math.Max(0, Math.Min(Sections.Count - 1, idx));
        }

        public DocSection SectionAt(int paraIndex)
        {
            return Sections[SectionIndexAt(paraIndex)];
        }

        /// <summary>在 offset 处插入分节符：当前段落截断，后续内容进入新节。</summary>
        public int InsertSectionBreak(int offset)
        {
            offset = Math.Max(0, Math.Min(Length, offset));
            var pos = PosAt(offset);
            var p = Paras[pos.P];
            p.EnsureRun();
            int r = Math.Min(pos.R, p.Runs.Count);
            var tail = new List<DRun>();
            if (r < p.Runs.Count)
            {
                var cut = p.Runs[r];
                if (pos.C < cut.Text.Length)
                {
                    var right = cut.Clone();
                    right.Text = cut.Text.Substring(pos.C);
                    cut.Text = cut.Text.Substring(0, pos.C);
                    tail.Add(right);
                }
                if (r + 1 < p.Runs.Count)
                {
                    tail.AddRange(p.Runs.GetRange(r + 1, p.Runs.Count - r - 1));
                    p.Runs.RemoveRange(r + 1, p.Runs.Count - r - 1);
                }
            }
            if (tail.Count == 0) tail.Add(new DRun { Text = "", Font = p.Runs.Count > 0 ? p.Runs[0].Font : Theme.UiFamily, Size = p.MaxSize });
            var np = new DPara { Align = p.Align, Bullet = p.Bullet, SpaceAfter = p.SpaceAfter, StyleName = p.StyleName };
            np.Runs.AddRange(tail);
            Paras.Insert(pos.P + 1, np);
            p.SectionBreak = true;
            int sec = SectionIndexAt(pos.P);
            var cur = Sections.Count == 0 ? new DocSection() : Sections[sec];
            var clone = cur.Clone();
            Sections.Insert(Math.Min(Sections.Count, sec + 1), clone);
            Version++;
            return ParaStart(pos.P + 1);
        }

        public int RevisionCount
        {
            get
            {
                int n = 0;
                foreach (var p in Paras) foreach (var r in p.Runs) if (r.Revision != RevisionKind.None && r.Text.Length > 0) n++;
                return n;
            }
        }

        /// <summary>在 offset 处插入手动分页符：拆段，后续段落带 PageBreakBefore。</summary>
        public int InsertPageBreak(int offset)
        {
            offset = Math.Max(0, Math.Min(Length, offset));
            var pos = PosAt(offset);
            var p = Paras[pos.P];
            p.EnsureRun();
            int r = Math.Min(pos.R, p.Runs.Count);
            var tail = new List<DRun>();
            if (r < p.Runs.Count)
            {
                var cut = p.Runs[r];
                if (pos.C < cut.Text.Length)
                {
                    var right = cut.Clone();
                    right.Text = cut.Text.Substring(pos.C);
                    cut.Text = cut.Text.Substring(0, pos.C);
                    tail.Add(right);
                }
                if (r + 1 < p.Runs.Count)
                {
                    tail.AddRange(p.Runs.GetRange(r + 1, p.Runs.Count - r - 1));
                    p.Runs.RemoveRange(r + 1, p.Runs.Count - r - 1);
                }
            }
            if (tail.Count == 0) tail.Add(new DRun { Text = "", Font = p.Runs.Count > 0 ? p.Runs[0].Font : Theme.UiFamily, Size = p.MaxSize });
            var np = new DPara
            {
                Align = p.Align, Bullet = p.Bullet, SpaceAfter = p.SpaceAfter,
                StyleName = p.StyleName, PageBreakBefore = true
            };
            np.Runs.AddRange(tail);
            Paras.Insert(pos.P + 1, np);
            Version++;
            return ParaStart(pos.P + 1);
        }

        public void ClearAllPageBreaks()
        {
            foreach (var p in Paras) p.PageBreakBefore = false;
            Version++;
        }

        public int PageBreakCount
        {
            get
            {
                int n = 0;
                foreach (var p in Paras) if (p.PageBreakBefore) n++;
                return n;
            }
        }

        public void MarkRange(int a, int b, RevisionKind kind)
        {
            ApplyStyle(a, b, r => r.Revision = kind);
        }

        public void AcceptAllRevisions()
        {
            foreach (var p in Paras)
            {
                for (int i = p.Runs.Count - 1; i >= 0; i--)
                {
                    if (p.Runs[i].Revision == RevisionKind.Delete) p.Runs.RemoveAt(i);
                    else p.Runs[i].Revision = RevisionKind.None;
                }
                if (p.Runs.Count == 0) p.Runs.Add(new DRun());
            }
            Version++;
        }

        public void RejectAllRevisions()
        {
            foreach (var p in Paras)
            {
                for (int i = p.Runs.Count - 1; i >= 0; i--)
                {
                    if (p.Runs[i].Revision == RevisionKind.Insert) p.Runs.RemoveAt(i);
                    else p.Runs[i].Revision = RevisionKind.None;
                }
                if (p.Runs.Count == 0) p.Runs.Add(new DRun());
            }
            Version++;
        }

        public int ParaStart(int index)
        {
            int s = 0;
            for (int i = 0; i < index && i < Paras.Count; i++) s += Paras[i].Text.Length + 1;
            return s;
        }

        public int Length
        {
            get
            {
                if (Paras.Count == 0) return 0;
                int n = Paras.Count - 1;
                foreach (var p in Paras) n += p.Text.Length;
                return n;
            }
        }

        public int CharCount
        {
            get
            {
                int n = 0;
                foreach (var p in Paras)
                    foreach (var c in p.Text)
                        if (!char.IsWhiteSpace(c)) n++;
                return n;
            }
        }

        public DPos PosAt(int offset)
        {
            if (Paras.Count == 0) { Paras.Add(new DPara()); Paras[0].Runs.Add(new DRun()); }
            offset = Math.Max(0, Math.Min(Length, offset));
            int start = 0;
            for (int i = 0; i < Paras.Count; i++)
            {
                var p = Paras[i];
                int len = p.Text.Length;
                if (offset <= start + len)
                {
                    int local = offset - start;
                    if (p.Runs.Count == 0) p.Runs.Add(new DRun());
                    int r = 0;
                    while (r < p.Runs.Count - 1 && local > p.Runs[r].Text.Length)
                    {
                        local -= p.Runs[r].Text.Length;
                        r++;
                    }
                    local = Math.Max(0, Math.Min(local, p.Runs[r].Text.Length));
                    return new DPos(i, r, local);
                }
                start += len + 1;
            }
            var last = Paras[Paras.Count - 1];
            last.EnsureRun();
            return new DPos(Paras.Count - 1, last.Runs.Count - 1, last.Runs[last.Runs.Count - 1].Text.Length);
        }

        public int OffsetOf(DPos pos)
        {
            if (pos.P < 0) return 0;
            if (pos.P >= Paras.Count) return Length;
            var p = Paras[pos.P];
            int off = ParaStart(pos.P);
            for (int i = 0; i < pos.R && i < p.Runs.Count; i++) off += p.Runs[i].Text.Length;
            return off + Math.Max(0, Math.Min(pos.C, p.Runs.Count > pos.R ? p.Runs[pos.R].Text.Length : 0));
        }

        public DRun StyleAt(int offset)
        {
            var pos = PosAt(offset);
            var p = Paras[pos.P];
            if (p.Runs.Count == 0) { p.Runs.Add(new DRun()); }
            int r = Math.Min(pos.R, p.Runs.Count - 1);
            if (pos.C >= p.Runs[r].Text.Length && r + 1 < p.Runs.Count) r++;
            var clone = p.Runs[r].Clone();
            clone.Text = "";
            return clone;
        }

        private DPos SplitRunAt(DPos pos)
        {
            if (pos.P >= Paras.Count) pos = new DPos(Paras.Count - 1, 0, 0);
            var p = Paras[pos.P];
            p.EnsureRun();
            if (pos.R >= p.Runs.Count) return new DPos(pos.P, p.Runs.Count, 0);
            var r = p.Runs[pos.R];
            if (pos.C <= 0) return new DPos(pos.P, pos.R, 0);
            if (pos.C >= r.Text.Length) return new DPos(pos.P, pos.R + 1, 0);
            var tail = r.Clone();
            tail.Text = r.Text.Substring(pos.C);
            r.Text = r.Text.Substring(0, pos.C);
            p.Runs.Insert(pos.R + 1, tail);
            return new DPos(pos.P, pos.R + 1, 0);
        }

        public int InsertText(int offset, string text, DRun proto)
        {
            if (string.IsNullOrEmpty(text)) return offset;
            text = text.Replace("\r\n", "\n").Replace('\r', '\n');
            offset = Math.Max(0, Math.Min(Length, offset));
            DPos pos = SplitRunAt(PosAt(offset));

            string[] lines = text.Split('\n');
            int p = pos.P;
            int r = Math.Min(pos.R, Paras[p].Runs.Count);

            for (int i = 0; i < lines.Length; i++)
            {
                var dp = Paras[p];
                var nr = proto != null ? proto.Clone() : new DRun();
                nr.Text = lines[i];
                if (r > dp.Runs.Count) r = dp.Runs.Count;
                dp.Runs.Insert(r, nr);

                if (i < lines.Length - 1)
                {
                    var np = new DPara { Align = dp.Align, Bullet = dp.Bullet, SpaceAfter = dp.SpaceAfter, StyleName = dp.StyleName };
                    int from = r + 1;
                    if (from < dp.Runs.Count)
                    {
                        np.Runs.AddRange(dp.Runs.GetRange(from, dp.Runs.Count - from));
                        dp.Runs.RemoveRange(from, dp.Runs.Count - from);
                    }
                    if (np.Runs.Count == 0)
                    {
                        var tail = nr.Clone();
                        tail.Text = "";
                        np.Runs.Add(tail);
                    }
                    Paras.Insert(p + 1, np);
                    p++;
                    r = 0;
                }
            }

            Version++;
            return offset + text.Length;
        }

        private void DeleteInPara(int pi, int localStart, int count)
        {
            if (count <= 0) return;
            var p = Paras[pi];
            int pos = 0;
            foreach (var r in p.Runs)
            {
                int len = r.Text.Length;
                if (count <= 0) break;
                if (localStart < pos + len)
                {
                    int from = Math.Max(0, localStart - pos);
                    int take = Math.Min(count, len - from);
                    if (take > 0)
                    {
                        r.Text = r.Text.Remove(from, take);
                        count -= take;
                        localStart += take;
                    }
                }
                pos += len;
            }
            TrimRuns(p);
        }

        private void TrimRuns(DPara p)
        {
            for (int i = p.Runs.Count - 1; i >= 0; i--)
                if (p.Runs[i].Text.Length == 0 && p.Runs.Count > 1) p.Runs.RemoveAt(i);
            p.EnsureRun();
        }

        private void MergePara(int index)
        {
            if (index < 0 || index + 1 >= Paras.Count) return;
            var a = Paras[index];
            var b = Paras[index + 1];
            if (b.Runs.Count > 0) a.Runs.AddRange(b.Runs);
            Paras.RemoveAt(index + 1);
            TrimRuns(a);
        }

        public void DeleteRange(int a, int b)
        {
            if (b < a) { int t = a; a = b; b = t; }
            b = Math.Min(b, Length);
            a = Math.Max(0, a);
            if (b <= a) return;

            while (a < b)
            {
                var pa = PosAt(a);
                int ps = ParaStart(pa.P);
                int len = Paras[pa.P].Text.Length;
                if (a + (b - a) <= ps + len)
                {
                    DeleteInPara(pa.P, a - ps, b - a);
                    break;
                }
                int toEnd = (ps + len) - a;
                if (toEnd > 0) DeleteInPara(pa.P, a - ps, toEnd);
                if (pa.P + 1 < Paras.Count)
                {
                    MergePara(pa.P);
                    b--;
                }
                else break;
            }
            Version++;
        }

        public string TextInRange(int a, int b)
        {
            if (b < a) { int t = a; a = b; b = t; }
            a = Math.Max(0, a); b = Math.Min(Length, b);
            var sb = new System.Text.StringBuilder();
            int start = a;
            while (start < b)
            {
                var pos = PosAt(start);
                int ps = ParaStart(pos.P);
                int len = Paras[pos.P].Text.Length;
                int take = Math.Min(len - (start - ps), b - start);
                if (take <= 0)
                {
                    sb.Append('\n');
                    start++;
                    continue;
                }
                sb.Append(Paras[pos.P].Text.Substring(start - ps, take));
                start += take;
                if (start < b && start - ps >= len)
                {
                    sb.Append('\n');
                    start++;
                }
            }
            return sb.ToString();
        }

        public void ApplyStyle(int a, int b, Action<DRun> apply)
        {
            if (b < a) { int t = a; a = b; b = t; }
            a = Math.Max(0, a); b = Math.Min(Length, b);
            if (b <= a) return;

            for (int i = 0; i < Paras.Count; i++)
            {
                int ps = ParaStart(i);
                int len = Paras[i].Text.Length;
                int l1 = Math.Max(0, a - ps);
                int l2 = Math.Min(len, b - ps);
                if (l1 >= l2) continue;
                ApplyParaStyle(Paras[i], l1, l2, apply);
            }
            Version++;
        }

        private void ApplyParaStyle(DPara p, int l1, int l2, Action<DRun> apply)
        {
            var result = new List<DRun>();
            int pos = 0;
            foreach (var run in p.Runs)
            {
                int rs = pos;
                int re = pos + run.Text.Length;
                pos = re;

                if (re <= l1 || rs >= l2 || run.Text.Length == 0)
                {
                    result.Add(run);
                    continue;
                }

                if (rs < l1)
                {
                    var left = run.Clone();
                    left.Text = run.Text.Substring(0, l1 - rs);
                    result.Add(left);
                }
                int s = Math.Max(rs, l1);
                int e = Math.Min(re, l2);
                var mid = run.Clone();
                mid.Text = run.Text.Substring(s - rs, e - s);
                apply(mid);
                result.Add(mid);

                if (re > l2)
                {
                    var right = run.Clone();
                    right.Text = run.Text.Substring(l2 - rs);
                    result.Add(right);
                }
            }
            if (result.Count == 0) result.Add(new DRun());
            p.Runs = result;
        }

        public void ApplyParagraph(int a, int b, Action<DPara> apply)
        {
            if (b < a) { int t = a; a = b; b = t; }
            int p1 = PosAt(a).P;
            int p2 = PosAt(b).P;
            for (int i = p1; i <= p2 && i < Paras.Count; i++) apply(Paras[i]);
            Version++;
        }

        public void Normalize()
        {
            if (Sections.Count == 0) Sections.Add(new DocSection());
            if (Styles.Count == 0) Styles = DefaultStyles();
            foreach (var s in Sections)
            {
                if (string.IsNullOrEmpty(s.HeaderText)) s.HeaderText = "";
                if (string.IsNullOrEmpty(s.FooterText)) s.FooterText = "";
            }
            if (Paras.Count == 0) Paras.Add(new DPara());
            foreach (var p in Paras)
            {
                TrimRuns(p);
                if (p.SpaceAfter < 0) p.SpaceAfter = 0;
            }
        }

        public int WordStart(int offset)
        {
            var pos = PosAt(offset);
            int ps = ParaStart(pos.P);
            string t = Paras[pos.P].Text;
            int i = Math.Min(Math.Max(0, offset - ps), t.Length);
            if (i > 0)
            {
                int cls = CharClass(t[i - 1]);
                while (i > 0 && CharClass(t[i - 1]) == cls) i--;
            }
            return ps + i;
        }

        public int WordEnd(int offset)
        {
            var pos = PosAt(offset);
            int ps = ParaStart(pos.P);
            string t = Paras[pos.P].Text;
            int i = Math.Min(Math.Max(0, offset - ps), t.Length);
            if (i >= t.Length) return ps + i;
            int cls = CharClass(t[i]);
            if (cls == 3) return ps + i;
            while (i < t.Length && CharClass(t[i]) == cls) i++;
            return ps + i;
        }

        private static int CharClass(char c)
        {
            if (char.IsWhiteSpace(c)) return 3;
            if (char.IsLetterOrDigit(c) || c == '_') return 0;
            if (c >= 0x2E80) return 1;
            return 2;
        }
    }
}

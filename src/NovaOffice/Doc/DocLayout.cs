using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace NovaOffice.Doc
{
    public class DChar
    {
        public int Run;
        public int C;
        public float X;
        public float W;
        public char Ch;
    }

    public class DLine
    {
        public int P;
        public int CS;
        public int CE;
        public List<DChar> Chars = new List<DChar>();
        public float X0;
        public float X1;
        public float Y;
        public float H = 20;
        public int Page;
        public bool Bullet;
        public bool IsFirstOfPara;
        public bool Justified;
        public DTable Table;
        public DImage Image;
        public int Section;
    }

    /// <summary>把文档流排成行与页，坐标以 96DPI、100% 缩放为基准。</summary>
    public class DocLayout
    {
        public const float PageW = 794f;
        public const float PageH = 1123f;
        public const float Margin = 72f;
        public const float Gap = 26f;
        public const float ContentW = PageW - Margin * 2;
        public const float ContentH = PageH - Margin * 2;

        public readonly List<DLine> Lines = new List<DLine>();
        public int Pages = 1;
        public float Height;
        public int[] ParaStarts = new int[0];
        public float MaxLineWidth;

        private readonly Dictionary<string, float> _widthCache = new Dictionary<string, float>();

        private float Measure(Graphics g, string family, float size, FontStyle style, char c)
        {
            string key = family + "|" + size.ToString("0.##") + "|" + (int)style + "|" + c;
            float w;
            if (_widthCache.TryGetValue(key, out w)) return w;
            var f = DocFonts.Get(family, size, style);
            var sf = StringFormat.GenericTypographic;
            w = g.MeasureString(c.ToString(), f, 1000, sf).Width;
            _widthCache[key] = w;
            return w;
        }

        public void Build(DocModel model, Graphics g)
        {
            Lines.Clear();
            _widthCache.Clear();
            int pc = model.Paras.Count;
            ParaStarts = new int[pc];
            int acc = 0;
            for (int i = 0; i < pc; i++)
            {
                ParaStarts[i] = acc;
                acc += model.Paras[i].Text.Length + 1;
            }

            float y = 0;
            int page = 0;
            int section = 0;

            for (int pi = 0; pi < pc; pi++)
            {
                if (pi > 0 && model.Paras[pi - 1].SectionBreak)
                {
                    page++;
                    y = page * ContentH;
                    section++;
                }
                var p = model.Paras[pi];
                if (p.PageBreakBefore && !(pi > 0 && model.Paras[pi - 1].SectionBreak))
                {
                    page++;
                    y = page * ContentH;
                }
                if (p.Table != null)
                {
                    float th = p.Table.Height;
                    if (y + th > (page + 1) * ContentH - 0.5f)
                    {
                        page++;
                        y = page * ContentH;
                    }
                    var tl = new DLine
                    {
                        P = pi, CS = 0, CE = 0, X0 = 0, X1 = ContentW,
                        Y = y, H = th, Page = page, Table = p.Table, IsFirstOfPara = true, Section = section
                    };
                    Lines.Add(tl);
                    y += th + Math.Max(4f, p.SpaceAfter);
                    continue;
                }
                if (p.Image != null)
                {
                    float h = ContentW * p.Image.PixelH / Math.Max(1f, p.Image.PixelW);
                    if (h > ContentH * 0.85f) h = ContentH * 0.85f;
                    if (y + h > (page + 1) * ContentH - 0.5f)
                    {
                        page++;
                        y = page * ContentH;
                    }
                    Lines.Add(new DLine
                    {
                        P = pi, CS = 0, CE = 0, X0 = 0, X1 = ContentW,
                        Y = y, H = h, Page = page, Image = p.Image, IsFirstOfPara = true, Section = section
                    });
                    y += h + Math.Max(4f, p.SpaceAfter);
                    continue;
                }
                p.EnsureRun();
                float indent = p.Bullet ? 28f : 0f;
                var flat = new List<DChar>();
                int totalChars = 0;
                for (int ri = 0; ri < p.Runs.Count; ri++)
                {
                    var run = p.Runs[ri];
                    for (int ci = 0; ci < run.Text.Length; ci++)
                    {
                        char c = run.Text[ci];
                        float w = Measure(g, run.Font, run.Size, run.Style, c);
                        flat.Add(new DChar { Run = ri, C = ci, Ch = c, W = w });
                        totalChars++;
                    }
                }

                float hUnit = p.MaxSize * 1.78f;
                if (hUnit < 18f) hUnit = 18f;

                if (flat.Count == 0)
                {
                    var line = new DLine { P = pi, CS = 0, CE = 0, X0 = indent, X1 = indent, H = hUnit, Bullet = p.Bullet, IsFirstOfPara = true, Section = section };
                    if (y + line.H > (page + 1) * ContentH - 0.5f)
                    {
                        page++;
                        y = page * ContentH;
                    }
                    line.Page = page;
                    line.Y = y;
                    Lines.Add(line);
                    y += line.H + p.SpaceAfter * 1.333f;
                    continue;
                }

                int s = 0;
                bool firstLine = true;
                while (s < flat.Count)
                {
                    float left = indent;
                    float avail = ContentW - left;
                    int e = s;
                    float sum = 0;
                    int lastSpace = -1;
                    while (e < flat.Count)
                    {
                        float w = flat[e].W;
                        if (sum + w > avail && e > s) break;
                        if (flat[e].Ch == ' ') lastSpace = e;
                        sum += w;
                        e++;
                    }
                    if (e < flat.Count && lastSpace > s && lastSpace + 1 > s)
                        e = lastSpace + 1;
                    if (e <= s) e = s + 1;

                    float x = left;
                    for (int k = s; k < e; k++)
                    {
                        flat[k].X = x;
                        x += flat[k].W;
                    }

                    // Office 的段落对齐必须在排版阶段生效：居中/右对齐平移整行，
                    // 两端对齐在非末行拉伸字符间距，否则只写入 DOCX 而屏幕上看不出变化。
                    float width = x - left;
                    float shift = 0;
                    bool justify = false;
                    if (p.Align == HAlign.Center) shift = (ContentW - width) / 2f - left;
                    else if (p.Align == HAlign.Right) shift = ContentW - width - left;
                    else if (p.Align == HAlign.Justify && e < flat.Count && (e - s) > 1)
                    {
                        justify = true;
                        float extra = (ContentW - width) / (e - s - 1);
                        if (extra < 0) extra = 0;
                        for (int k = s; k < e; k++) flat[k].X += extra * (k - s);
                        width = ContentW;
                    }
                    if (shift != 0)
                    {
                        for (int k = s; k < e; k++) flat[k].X += shift;
                        x += shift;
                    }

                    var line = new DLine
                    {
                        P = pi,
                        CS = s,
                        CE = e,
                        X0 = left + shift,
                        X1 = x,
                        H = hUnit,
                        Bullet = p.Bullet,
                        IsFirstOfPara = firstLine,
                        Justified = justify,
                        Section = section
                    };
                    for (int k = s; k < e; k++) line.Chars.Add(flat[k]);

                    if (y + line.H > (page + 1) * ContentH - 0.5f)
                    {
                        page++;
                        y = page * ContentH;
                    }
                    line.Page = page;
                    line.Y = y;
                    Lines.Add(line);
                    y += line.H;

                    if (e >= flat.Count)
                    {
                        y += p.SpaceAfter * 1.333f;
                    }

                    s = e;
                    firstLine = false;
                }
            }

            Pages = Math.Max(1, page + 1);
            Height = Pages * ContentH;
            float maxW = 0;
            foreach (var l in Lines) if (l.X1 > maxW) maxW = l.X1;
            MaxLineWidth = maxW;
        }

        public int SectionOfPage(int page)
        {
            foreach (var l in Lines) if (l.Page == page) return l.Section;
            return 0;
        }

        public int ParaGlobalStart(DLine line)        {
            return ParaStarts[line.P] + line.CS;
        }

        public int ParaGlobalEnd(DLine line)
        {
            return ParaStarts[line.P] + line.CE;
        }

        public DLine FindLine(int offset, bool preferNextLine)
        {
            if (Lines.Count == 0) return null;
            DLine candidate = null;
            foreach (var l in Lines)
            {
                int gs = ParaGlobalStart(l);
                int ge = ParaGlobalEnd(l);
                if (offset < gs) continue;
                if (offset > ge) continue;
                candidate = l;
                if (offset == ge)
                {
                    int idx = Lines.IndexOf(l);
                    if (idx + 1 < Lines.Count)
                    {
                        var nx = Lines[idx + 1];
                        if (nx.P == l.P && nx.CS == l.CE) continue;
                    }
                    return l;
                }
                if (offset < ge) return l;
            }
            return candidate ?? Lines[Lines.Count - 1];
        }

        public float XAt(DLine line, int offset)
        {
            int gs = ParaGlobalStart(line);
            int idx = offset - gs;
            if (idx <= 0) return line.X0;
            if (idx >= line.Chars.Count) return line.X1;
            return line.Chars[idx].X;
        }

        public int HitTest(float x, float y)
        {
            if (Lines.Count == 0) return 0;
            DLine hit = null;
            float best = float.MaxValue;
            foreach (var l in Lines)
            {
                float ly = l.Y;
                if (y >= ly - 2 && y <= ly + l.H + 2)
                {
                    hit = l;
                    break;
                }
                float d = Math.Min(Math.Abs(y - ly), Math.Abs(y - (ly + l.H)));
                if (d < best) { best = d; hit = l; }
            }
            if (hit == null) hit = Lines[Lines.Count - 1];

            int gs = ParaGlobalStart(hit);
            if (hit.Chars.Count == 0) return gs;
            if (x <= hit.X0) return gs;

            for (int i = 0; i < hit.Chars.Count; i++)
            {
                var c = hit.Chars[i];
                if (x < c.X + c.W * 0.5f) return gs + i;
                if (x < c.X + c.W)
                {
                    if (i + 1 <= hit.Chars.Count) return gs + i + 1;
                }
            }
            return gs + hit.Chars.Count;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using NovaOffice.Slide;

namespace NovaOffice.IO
{
    /// <summary>
    /// PowerPoint 97-2003（.ppt）原生读取：CFB + PowerPoint Document 记录树。
    /// 以“大纲文本”方式导入每页标题与正文，保留页序与文字；复杂版式、图片和动画不导入。
    /// </summary>
    public static class PptReader
    {
        private const int SlideListWithText = 4080;
        private const int SlidePersistAtom = 1011;
        private const int TextCharsAtom = 4000;
        private const int TextBytesAtom = 4008;
        private const int DocumentAtom = 1001;

        public static Deck Load(string path)
        {
            var cfb = CfbFile.Open(path);
            var doc = cfb.GetStream("PowerPoint Document");
            if (doc == null) throw new InvalidDataException("PPT 缺少 PowerPoint Document 流");
            if (cfb.Has("EncryptedSummary")) throw new InvalidDataException("该 PPT 已加密，暂不支持读取加密演示文稿");

            var deck = new Deck();
            int width = 0, height = 0;
            FindDocumentSize(doc, 0, doc.Length, ref width, ref height, 0);
            int pageW = 1280;
            float contentW = 1088f;
            float contentH = 560f;
            if (width > 0 && height > 0)
            {
                float ratio = (float)width / height;
                if (ratio < 1.5f)
                {
                    contentH = 720f;
                    contentW = Math.Min(1088f, contentH * ratio);
                }
            }

            var slideTexts = new List<List<TextBlock>>();
            CollectSlideContainers(doc, 0, doc.Length, slideTexts, 0);

            if (slideTexts.Count == 0)
            {
                // 退化路径：从 SlideListWithText 大纲提取，至少保留页序与文字
                var outline = new List<string>();
                ReadSlideList(doc, 0, doc.Length, outline, 0);
                if (outline.Count == 0)
                {
                    var all = new StringBuilder();
                    CollectText(doc, 0, doc.Length, all, 0);
                    outline.Add(all.ToString());
                }
                foreach (var raw in outline)
                {
                    var blocks = new List<TextBlock>();
                    var parts = SplitParagraphs(raw);
                    if (parts.Count == 0) blocks.Add(new TextBlock(0, ""));
                    else
                    {
                        blocks.Add(new TextBlock(0, parts[0]));
                        if (parts.Count > 1)
                        {
                            var body = new StringBuilder();
                            for (int i = 1; i < parts.Count; i++) body.AppendLine(parts[i]);
                            blocks.Add(new TextBlock(1, body.ToString().TrimEnd()));
                        }
                    }
                    slideTexts.Add(blocks);
                }
            }

            float ox = (pageW - contentW) / 2f;
            foreach (var blocks in slideTexts)
            {
                var page = new SlidePage { Bg = Color.White };
                bool hasTitle = false;
                float bodyY = 218f;
                int blockIndex = 0;
                foreach (var b in blocks)
                {
                    string text = NormalizeText(b.Text);
                    if (text.Length == 0) continue;
                    bool title = (blockIndex == 0 || b.HeaderType == 0 || b.HeaderType == 4 || b.HeaderType == 3) && !hasTitle;
                    blockIndex++;
                    if (title)
                    {
                        hasTitle = true;
                        page.Elements.Add(new ShEle
                        {
                            Kind = ShKind.Text,
                            X = ox + 8, Y = 58, W = contentW - 16, H = 136,
                            Text = text,
                            FontSize = 40, Bold = true,
                            Color = Color.FromArgb(18, 20, 24), Align = ShAlign.Left
                        });
                        page.Elements.Add(new ShEle
                        {
                            Kind = ShKind.Rect,
                            X = ox + 8, Y = 196, W = 96, H = 5,
                            Fill = Color.FromArgb(0, 208, 156), Line = Color.Transparent
                        });
                    }
                    else
                    {
                        int lines = Math.Max(1, text.Split('\n').Length);
                        float h = Math.Min(430f, 34f * lines + 12f);
                        if (bodyY + h > 690) h = Math.Max(40f, 700 - bodyY);
                        page.Elements.Add(new ShEle
                        {
                            Kind = ShKind.Text,
                            X = ox + 20, Y = bodyY, W = contentW - 40, H = h,
                            Text = text,
                            FontSize = 22, Bold = false,
                            Color = Color.FromArgb(40, 44, 52), Align = ShAlign.Left
                        });
                        bodyY += h + 12f;
                    }
                }
                if (page.Elements.Count == 0)
                {
                    page.Elements.Add(new ShEle
                    {
                        Kind = ShKind.Text, X = ox + 20, Y = 64, W = contentW - 40, H = 80,
                        Text = "（此页无可提取的文字）", FontSize = 20,
                        Color = Color.FromArgb(150, 156, 166), Align = ShAlign.Left
                    });
                }
                deck.Pages.Add(page);
            }

            deck.Active = 0;
            return deck;
        }

        private sealed class TextBlock
        {
            public int HeaderType;
            public string Text;
            public TextBlock(int t, string s) { HeaderType = t; Text = s; }
        }

        private static void CollectSlideContainers(byte[] d, int start, int end, List<List<TextBlock>> slides, int depth)
        {
            if (depth > 18) return;
            int pos = start;
            while (pos + 8 <= end)
            {
                ushort vi = BitConverter.ToUInt16(d, pos);
                int recType = BitConverter.ToUInt16(d, pos + 2);
                int recLen = (int)BitConverter.ToUInt32(d, pos + 4);
                int dataStart = pos + 8;
                if (dataStart + recLen > end || recLen < 0) break;
                int ver = vi & 0x0F;

                if (recType == 1006 && recLen > 0) // SlideContainer
                {
                    var blocks = new List<TextBlock>();
                    CollectTextBlocks(d, dataStart, dataStart + recLen, blocks, 0);
                    slides.Add(blocks);
                }
                else if (ver == 0x0F)
                {
                    CollectSlideContainers(d, dataStart, dataStart + recLen, slides, depth + 1);
                }
                pos = dataStart + recLen;
            }
        }

        private static void CollectTextBlocks(byte[] d, int start, int end, List<TextBlock> blocks, int depth)
        {
            if (depth > 18) return;
            int pos = start;
            int header = -1;
            while (pos + 8 <= end)
            {
                ushort vi = BitConverter.ToUInt16(d, pos);
                int recType = BitConverter.ToUInt16(d, pos + 2);
                int recLen = (int)BitConverter.ToUInt32(d, pos + 4);
                int dataStart = pos + 8;
                if (dataStart + recLen > end || recLen < 0) break;
                if (recType == 3999 && recLen >= 4) // TextHeaderAtom
                    header = BitConverter.ToInt32(d, dataStart);
                else if (recType == TextCharsAtom && recLen >= 2)
                    blocks.Add(new TextBlock(header, Encoding.Unicode.GetString(d, dataStart, recLen - recLen % 2)));
                else if (recType == TextBytesAtom && recLen > 0)
                {
                    string s;
                    try { s = Encoding.GetEncoding(1252).GetString(d, dataStart, recLen); }
                    catch { s = Encoding.Default.GetString(d, dataStart, recLen); }
                    blocks.Add(new TextBlock(header, s));
                }
                if ((vi & 0x0F) == 0x0F)
                    CollectTextBlocks(d, dataStart, dataStart + recLen, blocks, depth + 1);
                pos = dataStart + recLen;
            }
        }

        private static string NormalizeText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace("\r\n", "\n").Replace('\r', '\n');
            while (s.EndsWith("\n")) s = s.Substring(0, s.Length - 1);
            return s.Trim();
        }

        private static void FindDocumentSize(byte[] d, int start, int end, ref int w, ref int h, int depth)
        {
            if (depth > 12) return;
            int pos = start;
            while (pos + 8 <= end)
            {
                ushort verInst = BitConverter.ToUInt16(d, pos);
                int recType = BitConverter.ToUInt16(d, pos + 2);
                int recLen = (int)BitConverter.ToUInt32(d, pos + 4);
                int dataStart = pos + 8;
                if (dataStart + recLen > end || recLen < 0) break;
                int ver = verInst & 0x0F;
                if (recType == DocumentAtom && recLen >= 8 && w == 0)
                {
                    int sx = BitConverter.ToInt32(d, dataStart);
                    int sy = BitConverter.ToInt32(d, dataStart + 4);
                    if (sx > 1000 && sy > 1000 && sx < 200000000 && sy < 200000000) { w = sx; h = sy; }
                }
                if (ver == 0x0F)
                    FindDocumentSize(d, dataStart, dataStart + recLen, ref w, ref h, depth + 1);
                pos = dataStart + recLen;
            }
        }

        private static void ReadSlideList(byte[] d, int start, int end, List<string> slide, int depth)
        {
            if (depth > 12) return;
            int pos = start;
            while (pos + 8 <= end)
            {
                ushort verInst = BitConverter.ToUInt16(d, pos);
                int recType = BitConverter.ToUInt16(d, pos + 2);
                int recLen = (int)BitConverter.ToUInt32(d, pos + 4);
                int dataStart = pos + 8;
                if (dataStart + recLen > end || recLen < 0) break;
                int ver = verInst & 0x0F;
                int inst = verInst >> 4;

                if (recType == SlideListWithText && inst == 0 && ver == 0x0F)
                {
                    ParseSlideListBody(d, dataStart, dataStart + recLen, slide);
                    return;
                }
                if (ver == 0x0F)
                    ReadSlideList(d, dataStart, dataStart + recLen, slide, depth + 1);
                pos = dataStart + recLen;
            }
        }

        private static void ParseSlideListBody(byte[] d, int start, int end, List<string> slide)
        {
            int pos = start;
            bool started = false;
            var text = new StringBuilder();
            while (pos + 8 <= end)
            {
                ushort verInst = BitConverter.ToUInt16(d, pos);
                int recType = BitConverter.ToUInt16(d, pos + 2);
                int recLen = (int)BitConverter.ToUInt32(d, pos + 4);
                int dataStart = pos + 8;
                if (dataStart + recLen > end || recLen < 0) break;
                if (recType == SlidePersistAtom)
                {
                    if (started) slide.Add(text.ToString());
                    text.Length = 0;
                    started = true;
                }
                else if (recType == TextCharsAtom && recLen >= 2)
                {
                    text.Append(Encoding.Unicode.GetString(d, dataStart, recLen - recLen % 2));
                }
                else if (recType == TextBytesAtom && recLen > 0)
                {
                    text.Append(Encoding.Default.GetString(d, dataStart, recLen));
                }
                pos = dataStart + recLen;
            }
            if (started) slide.Add(text.ToString());
            else if (text.Length > 0) slide.Add(text.ToString());
        }

        private static void CollectText(byte[] d, int start, int end, StringBuilder sb, int depth)
        {
            if (depth > 12) return;
            int pos = start;
            while (pos + 8 <= end)
            {
                ushort verInst = BitConverter.ToUInt16(d, pos);
                int recType = BitConverter.ToUInt16(d, pos + 2);
                int recLen = (int)BitConverter.ToUInt32(d, pos + 4);
                int dataStart = pos + 8;
                if (dataStart + recLen > end || recLen < 0) break;
                if (recType == TextCharsAtom && recLen >= 2)
                    sb.Append(Encoding.Unicode.GetString(d, dataStart, recLen - recLen % 2));
                else if (recType == TextBytesAtom && recLen > 0)
                    sb.Append(Encoding.Default.GetString(d, dataStart, recLen));
                if ((verInst & 0x0F) == 0x0F)
                    CollectText(d, dataStart, dataStart + recLen, sb, depth + 1);
                pos = dataStart + recLen;
            }
        }

        private static List<string> SplitParagraphs(string text)
        {
            var list = new List<string>();
            var cur = new StringBuilder();
            foreach (char c in text)
            {
                if (c == '\r' || c == '\n')
                {
                    list.Add(cur.ToString());
                    cur.Length = 0;
                }
                else if (c >= 0x20 || c == '\t') cur.Append(c);
            }
            if (cur.Length > 0 || list.Count == 0) list.Add(cur.ToString());
            while (list.Count > 0 && list[list.Count - 1].Length == 0) list.RemoveAt(list.Count - 1);
            return list;
        }
    }
}

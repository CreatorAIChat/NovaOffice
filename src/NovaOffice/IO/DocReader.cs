using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using NovaOffice.Doc;

namespace NovaOffice.IO
{
    /// <summary>
    /// Word 97-2003（.doc）原生读取：CFB + WordDocument / Table 流 + 分段表（Piece Table）。
    /// 只提取文字与段落，不依赖 Office/WPS；复杂域、图形与嵌入对象会被跳过。
    /// </summary>
    public static class DocReader
    {
        public static DocModel Load(string path)
        {
            var cfb = CfbFile.Open(path);
            var word = cfb.GetStream("WordDocument");
            if (word == null) throw new InvalidDataException("DOC 缺少 WordDocument 流");
            if (word.Length < 0x200) throw new InvalidDataException("DOC 结构不完整");

            ushort ident = BitConverter.ToUInt16(word, 0);
            if (ident != 0xA5EC) throw new InvalidDataException("不是 Word 97-2003 文档（标识不匹配）");

            ushort flags = BitConverter.ToUInt16(word, 0x0A);
            if ((flags & 0x0100) != 0) throw new InvalidDataException("该 DOC 已加密，暂不支持读取加密文档");

            string tableName = (flags & 0x0200) != 0 ? "1Table" : "0Table";
            var table = cfb.GetStream(tableName);
            if (table == null) table = cfb.GetStream("0Table", "1Table");
            if (table == null) throw new InvalidDataException("DOC 缺少 Table 流");

            if (word.Length < 0x01AA) throw new InvalidDataException("DOC FIB 不完整");
            int fcClx = BitConverter.ToInt32(word, 0x01A2);
            int lcbClx = BitConverter.ToInt32(word, 0x01A6);
            if (fcClx < 0 || lcbClx <= 0 || fcClx + lcbClx > table.Length)
                throw new InvalidDataException("DOC 缺少分段表（可能为 Word 6/95 格式）");

            var text = ReadPieceTable(word, table, fcClx, lcbClx);
            var model = BuildModel(text);
            return model;
        }

        private static string ReadPieceTable(byte[] word, byte[] table, int fcClx, int lcbClx)
        {
            int p = fcClx;
            int end = fcClx + lcbClx;
            while (p < end && table[p] == 0x01)
            {
                if (p + 3 > end) break;
                int cb = BitConverter.ToUInt16(table, p + 1);
                p += 3 + cb;
            }
            if (p >= end || table[p] != 0x02)
                throw new InvalidDataException("DOC 分段表格式异常");
            p++;
            if (p + 4 > end) throw new InvalidDataException("DOC 分段表长度异常");
            int lcb = BitConverter.ToInt32(table, p);
            p += 4;
            if (lcb < 4 || p + lcb > table.Length) throw new InvalidDataException("DOC 分段表越界");

            int n = (lcb - 4) / 12;
            if (n <= 0) return "";
            int cpBase = p;
            int pcdBase = p + 4 * (n + 1);
            var sb = new StringBuilder();

            Encoding compressedEncoding = null;
            try
            {
                int lid = BitConverter.ToUInt16(word, 0x06);
                int cp = CultureInfo.GetCultureInfo(lid).TextInfo.ANSICodePage;
                compressedEncoding = Encoding.GetEncoding(cp);
            }
            catch { }
            if (compressedEncoding == null)
            {
                try { compressedEncoding = Encoding.GetEncoding(1252); }
                catch { compressedEncoding = Encoding.Default; }
            }

            for (int i = 0; i < n; i++)
            {
                int cpStart = BitConverter.ToInt32(table, cpBase + i * 4);
                int cpEnd = BitConverter.ToInt32(table, cpBase + (i + 1) * 4);
                int count = cpEnd - cpStart;
                if (count <= 0) continue;
                int pcd = pcdBase + i * 8;
                if (pcd + 8 > table.Length) break;
                int fcRaw = BitConverter.ToInt32(table, pcd + 2);
                bool compressed = (fcRaw & 0x40000000) != 0;
                int fc = fcRaw & 0x3FFFFFFF;
                if (compressed) fc /= 2;

                if (compressed)
                {
                    if (fc < 0 || fc + count > word.Length) continue;
                    var bytes = new byte[count];
                    Buffer.BlockCopy(word, fc, bytes, 0, count);
                    string s;
                    try { s = compressedEncoding.GetString(bytes); }
                    catch { s = Encoding.Default.GetString(bytes); }
                    sb.Append(s);
                }
                else
                {
                    int bytes = count * 2;
                    if (fc < 0 || fc + bytes > word.Length) continue;
                    sb.Append(Encoding.Unicode.GetString(word, fc, bytes));
                }
            }
            return sb.ToString();
        }

        private static DocModel BuildModel(string raw)
        {
            var model = new DocModel();
            var lines = new List<string>();
            var cur = new StringBuilder();
            bool inFieldCode = false;

            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c == '\r')
                {
                    lines.Add(cur.ToString());
                    cur.Length = 0;
                    continue;
                }
                if (c == '\x13') { inFieldCode = true; continue; }
                if (c == '\x14') { inFieldCode = false; continue; }
                if (c == '\x15') { continue; }
                if (inFieldCode) continue;
                if (c == '\x07') { cur.Append('\t'); continue; }
                if (c == '\x0B' || c == '\x0C') { cur.Append(' '); continue; }
                if (c < 0x20 && c != '\t') continue;
                cur.Append(c);
            }
            lines.Add(cur.ToString());
            if (lines.Count > 1 && lines[lines.Count - 1].Length == 0) lines.RemoveAt(lines.Count - 1);

            if (lines.Count == 0) lines.Add("");
            foreach (var line in lines)
            {
                var p = new DPara();
                p.Runs.Add(new DRun { Text = line, Size = 11f });
                model.Paras.Add(p);
            }
            return model;
        }
    }
}

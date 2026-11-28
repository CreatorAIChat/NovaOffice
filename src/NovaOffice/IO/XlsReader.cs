using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using NovaOffice.Sheet;

namespace NovaOffice.IO
{
    /// <summary>
    /// Excel 97-2003（.xls）原生读取：CFB + BIFF8。
    /// 支持多工作表、共享字符串、数字 / RK / 布尔 / 错误值、公式缓存结果、字体加粗与数字格式。
    /// </summary>
    public static class XlsReader
    {
        private const int BOF = 0x0809;
        private const int EOF = 0x000A;
        private const int BOUNDSHEET = 0x0085;
        private const int SST = 0x00FC;
        private const int CONTINUE = 0x003C;
        private const int CODEPAGE = 0x0042;
        private const int DATEMODE = 0x0022;
        private const int FONT = 0x0031;
        private const int XF = 0x00E0;
        private const int FORMAT = 0x041E;

        private const int LABELSST = 0x00FD;
        private const int NUMBER = 0x0203;
        private const int RK = 0x027E;
        private const int MULRK = 0x00BD;
        private const int LABEL = 0x0204;
        private const int BOOLERR = 0x0205;
        private const int FORMULA = 0x0006;
        private const int STRING = 0x0207;
        private const int BLANK = 0x0201;
        private const int MULBLANK = 0x00BE;
        private const int FILEPASS = 0x002F;

        private sealed class BoundSheet
        {
            public string Name;
            public int Offset;
            public int Type;
        }

        public static Workbook Load(string path)
        {
            var cfb = CfbFile.Open(path);
            var stream = cfb.GetStream("Workbook", "Book");
            if (stream == null) throw new InvalidDataException("XLS 缺少 Workbook 流（可能不是 BIFF 工作簿）");
            return LoadStream(stream);
        }

        public static Workbook LoadStream(byte[] data)
        {
            if (data.Length < 8) throw new InvalidDataException("XLS 数据不完整");

            var wb = new Workbook();
            var sheets = new List<BoundSheet>();
            var sst = new List<string>();
            var fontsBold = new List<bool>();
            var xfFont = new List<int>();
            var xfFmt = new List<int>();
            var customFmt = new Dictionary<int, string>();
            int codepage = 1252;
            bool date1904 = false;
            bool encrypted = false;

            int pos = 0;
            while (pos + 4 <= data.Length)
            {
                int id = BitConverter.ToUInt16(data, pos);
                int len = BitConverter.ToUInt16(data, pos + 2);
                int start = pos + 4;
                if (start + len > data.Length) break;

                if (id == FILEPASS) encrypted = true;
                else if (id == CODEPAGE && len >= 2) codepage = BitConverter.ToUInt16(data, start);
                else if (id == DATEMODE && len >= 2) date1904 = BitConverter.ToUInt16(data, start) == 1;
                else if (id == BOUNDSHEET && len >= 8)
                {
                    var bs = new BoundSheet();
                    bs.Offset = BitConverter.ToInt32(data, start);
                    bs.Type = data[start + 5];
                    int cch = data[start + 6];
                    int flags = data[start + 7];
                    int sp = start + 8;
                    string name;
                    if ((flags & 1) != 0)
                    {
                        int n = Math.Min(cch, (len - 8) / 2);
                        name = Encoding.Unicode.GetString(data, sp, n * 2);
                    }
                    else
                    {
                        int n = Math.Min(cch, len - 8);
                        name = GetAnsi(data, sp, n, codepage);
                    }
                    bs.Name = string.IsNullOrEmpty(name) ? "Sheet" + (sheets.Count + 1) : name;
                    sheets.Add(bs);
                }
                else if (id == SST)
                {
                    var buf = new List<byte>(data.Length - start);
                    for (int i = 0; i < len; i++) buf.Add(data[start + i]);
                    int next = start + len;
                    while (next + 4 <= data.Length)
                    {
                        int nid = BitConverter.ToUInt16(data, next);
                        int nlen = BitConverter.ToUInt16(data, next + 2);
                        if (nid != CONTINUE) break;
                        int ns = next + 4;
                        if (ns + nlen > data.Length) break;
                        for (int i = 0; i < nlen; i++) buf.Add(data[ns + i]);
                        next = ns + nlen;
                    }
                    ParseSst(buf.ToArray(), codepage, sst);
                    pos = next;
                    continue;
                }
                else if (id == FONT && len >= 8)
                {
                    int weight = BitConverter.ToUInt16(data, start + 4);
                    fontsBold.Add(weight >= 700);
                }
                else if (id == XF && len >= 4)
                {
                    xfFont.Add(BitConverter.ToUInt16(data, start));
                    xfFmt.Add(BitConverter.ToUInt16(data, start + 2));
                }
                else if (id == FORMAT && len >= 4)
                {
                    int ifmt = BitConverter.ToUInt16(data, start);
                    int cch = BitConverter.ToUInt16(data, start + 2);
                    int flags = data[start + 4];
                    string code;
                    if ((flags & 1) != 0)
                        code = Encoding.Unicode.GetString(data, start + 5, Math.Min(cch, (len - 5) / 2) * 2);
                    else
                        code = GetAnsi(data, start + 5, Math.Min(cch, len - 5), codepage);
                    customFmt[ifmt] = code;
                }
                else if (id == EOF)
                {
                    pos = start + len;
                    break;
                }
                pos = start + len;
            }

            if (encrypted) throw new InvalidDataException("该 XLS 已加密，暂不支持读取加密工作簿");

            if (sheets.Count == 0)
            {
                wb.Sheets.Add(new SheetModel { Name = "Sheet1" });
                return wb;
            }

            foreach (var bs in sheets)
            {
                if (bs.Type != 0) continue; // 只取普通工作表
                if (bs.Offset <= 0 || bs.Offset >= data.Length) continue;
                var sh = new SheetModel { Name = bs.Name };
                ParseSheet(data, bs.Offset, sh, sst, fontsBold, xfFont, xfFmt, customFmt, codepage, date1904);
                wb.Sheets.Add(sh);
            }

            if (wb.Sheets.Count == 0)
            {
                var sh = new SheetModel { Name = "Sheet1" };
                wb.Sheets.Add(sh);
            }
            wb.Active = 0;
            return wb;
        }

        private static void ParseSst(byte[] d, int codepage, List<string> outList)
        {
            if (d.Length < 8) return;
            int unique = BitConverter.ToInt32(d, 4);
            int p = 8;
            for (int i = 0; i < unique && p + 3 <= d.Length; i++)
            {
                int cch = BitConverter.ToUInt16(d, p); p += 2;
                int flags = d[p]; p += 1;
                int runs = 0, extLen = 0;
                if ((flags & 0x08) != 0) { if (p + 2 > d.Length) break; runs = BitConverter.ToUInt16(d, p); p += 2; }
                if ((flags & 0x04) != 0) { if (p + 4 > d.Length) break; extLen = BitConverter.ToInt32(d, p); p += 4; }

                int bytes = ((flags & 0x01) != 0) ? cch * 2 : cch;
                if (p + bytes > d.Length) break;
                string s = (flags & 0x01) != 0
                    ? Encoding.Unicode.GetString(d, p, bytes)
                    : GetAnsi(d, p, bytes, codepage);
                p += bytes;
                if (runs > 0) p += runs * 4;
                if (extLen > 0) p += extLen;
                outList.Add(s);
            }
        }

        private static void ParseSheet(byte[] d, int start, SheetModel sh, List<string> sst,
            List<bool> fontsBold, List<int> xfFont, List<int> xfFmt,
            Dictionary<int, string> customFmt, int codepage, bool date1904)
        {
            int pos = start;
            int pendingFormulaRow = -1, pendingFormulaCol = -1;
            while (pos + 4 <= d.Length)
            {
                int id = BitConverter.ToUInt16(d, pos);
                int len = BitConverter.ToUInt16(d, pos + 2);
                int p = pos + 4;
                if (p + len > d.Length) break;
                if (id == EOF) break;

                switch (id)
                {
                    case LABELSST:
                        if (len >= 10)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            int idx = BitConverter.ToInt32(d, p + 6);
                            if (idx >= 0 && idx < sst.Count) Set(sh, r, c, sst[idx], xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                        }
                        break;

                    case NUMBER:
                        if (len >= 14)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            double v = BitConverter.ToDouble(d, p + 6);
                            Set(sh, r, c, v.ToString("R", CultureInfo.InvariantCulture), xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                        }
                        break;

                    case RK:
                        if (len >= 10)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            double v = DecodeRk(BitConverter.ToInt32(d, p + 6));
                            Set(sh, r, c, v.ToString("R", CultureInfo.InvariantCulture), xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                        }
                        break;

                    case MULRK:
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int first = BitConverter.ToUInt16(d, p + 2);
                            int n = (len - 6) / 6;
                            for (int i = 0; i < n; i++)
                            {
                                int xf = BitConverter.ToUInt16(d, p + 4 + i * 6);
                                double v = DecodeRk(BitConverter.ToInt32(d, p + 6 + i * 6));
                                Set(sh, r, first + i, v.ToString("R", CultureInfo.InvariantCulture), xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                            }
                        }
                        break;

                    case LABEL:
                        if (len >= 8)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            int cch = BitConverter.ToUInt16(d, p + 6);
                            int flags = d[p + 8];
                            string s;
                            if ((flags & 1) != 0)
                                s = Encoding.Unicode.GetString(d, p + 9, Math.Min(cch, (len - 9) / 2) * 2);
                            else
                                s = GetAnsi(d, p + 9, Math.Min(cch, len - 9), codepage);
                            Set(sh, r, c, s, xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                        }
                        break;

                    case BOOLERR:
                        if (len >= 8)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            byte v = d[p + 6];
                            byte isErr = d[p + 7];
                            string s = isErr == 0 ? (v != 0 ? "TRUE" : "FALSE") : ErrorText(v);
                            Set(sh, r, c, s, xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                        }
                        break;

                    case FORMULA:
                        if (len >= 14)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            ushort special = BitConverter.ToUInt16(d, p + 12);
                            if (special == 0xFFFF)
                            {
                                byte kind = d[p + 14];
                                if (kind == 0)
                                {
                                    pendingFormulaRow = r;
                                    pendingFormulaCol = c;
                                }
                                else if (kind == 1)
                                    Set(sh, r, c, d[p + 15] != 0 ? "TRUE" : "FALSE", xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                                else if (kind == 2)
                                    Set(sh, r, c, ErrorText(d[p + 15]), xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                            }
                            else
                            {
                                double v = BitConverter.ToDouble(d, p + 6);
                                Set(sh, r, c, v.ToString("R", CultureInfo.InvariantCulture), xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
                            }
                        }
                        break;

                    case STRING:
                        if (pendingFormulaRow >= 0 && len >= 3)
                        {
                            int cch = BitConverter.ToUInt16(d, p);
                            int flags = d[p + 2];
                            string s;
                            if ((flags & 1) != 0)
                                s = Encoding.Unicode.GetString(d, p + 3, Math.Min(cch, (len - 3) / 2) * 2);
                            else
                                s = GetAnsi(d, p + 3, Math.Min(cch, len - 3), codepage);
                            var cell = sh.Get(pendingFormulaRow, pendingFormulaCol, true);
                            cell.Raw = s;
                            pendingFormulaRow = pendingFormulaCol = -1;
                        }
                        break;

                    case BLANK:
                        if (len >= 6)
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int c = BitConverter.ToUInt16(d, p + 2);
                            int xf = BitConverter.ToUInt16(d, p + 4);
                            ApplyStyleOnly(sh, r, c, xf, fontsBold, xfFont, xfFmt, customFmt);
                        }
                        break;

                    case MULBLANK:
                        {
                            int r = BitConverter.ToUInt16(d, p);
                            int first = BitConverter.ToUInt16(d, p + 2);
                            int n = (len - 6) / 2;
                            for (int i = 0; i < n; i++)
                                ApplyStyleOnly(sh, r, first + i, BitConverter.ToUInt16(d, p + 4 + i * 2), fontsBold, xfFont, xfFmt, customFmt);
                        }
                        break;
                }
                pos = p + len;
            }
        }

        private static void Set(SheetModel sh, int r, int c, string raw, int xf,
            List<bool> fontsBold, List<int> xfFont, List<int> xfFmt,
            Dictionary<int, string> customFmt, bool date1904)
        {
            var cell = sh.Get(r, c, true);
            cell.Raw = raw ?? "";
            ApplyStyle(cell.Style, xf, fontsBold, xfFont, xfFmt, customFmt, date1904);
        }

        private static void ApplyStyleOnly(SheetModel sh, int r, int c, int xf,
            List<bool> fontsBold, List<int> xfFont, List<int> xfFmt,
            Dictionary<int, string> customFmt)
        {
            var cell = sh.Get(r, c, true);
            ApplyStyle(cell.Style, xf, fontsBold, xfFont, xfFmt, customFmt, false);
        }

        private static void ApplyStyle(CellStyle st, int xf,
            List<bool> fontsBold, List<int> xfFont, List<int> xfFmt,
            Dictionary<int, string> customFmt, bool date1904)
        {
            if (xf >= 0 && xf < xfFont.Count)
            {
                int fi = xfFont[xf];
                if (fi >= 0 && fi < fontsBold.Count) st.Bold = fontsBold[fi];
            }
            if (xf >= 0 && xf < xfFmt.Count)
            {
                int ifmt = xfFmt[xf];
                string code;
                customFmt.TryGetValue(ifmt, out code);
                st.NumFmt = MapNumFmt(ifmt, code);
            }
        }

        private static int MapNumFmt(int ifmt, string code)
        {
            if (ifmt >= 14 && ifmt <= 22) return 4;
            if (ifmt >= 45 && ifmt <= 47) return 4;
            if (ifmt >= 9 && ifmt <= 11) return 2;
            if (ifmt >= 5 && ifmt <= 8) return 3;
            if (ifmt >= 37 && ifmt <= 40) return 3;
            if (ifmt >= 1 && ifmt <= 4) return 1;
            if (!string.IsNullOrEmpty(code))
            {
                if (code.IndexOf('%') >= 0) return 2;
                if (code.IndexOf('y') >= 0 || code.IndexOf('m') >= 0 || code.IndexOf('d') >= 0) return 4;
                if (code.IndexOf('¥') >= 0 || code.IndexOf('$') >= 0) return 3;
                if (code.IndexOf("0.00") >= 0 || code.IndexOf("#,##0") >= 0) return 1;
            }
            return 0;
        }

        private static double DecodeRk(int rk)
        {
            bool isInt = (rk & 0x02) != 0;
            bool div100 = (rk & 0x01) != 0;
            double v;
            if (isInt)
                v = (int)(rk >> 2);
            else
                v = BitConverter.Int64BitsToDouble(((long)(rk & 0xFFFFFFFC)) << 32) ;
            if (div100) v /= 100.0;
            return v;
        }

        private static string ErrorText(byte code)
        {
            switch (code)
            {
                case 0x00: return "#NULL!";
                case 0x07: return "#DIV/0!";
                case 0x0F: return "#VALUE!";
                case 0x17: return "#REF!";
                case 0x1D: return "#NAME?";
                case 0x24: return "#NUM!";
                case 0x2A: return "#N/A";
                default: return "#ERR";
            }
        }

        private static string GetAnsi(byte[] d, int start, int len, int codepage)
        {
            if (len <= 0) return "";
            try
            {
                int cp = codepage;
                // BIFF8 的“压缩字符串”是单字节字符，即使 CODEPAGE 声明为 1200（UTF-16）也按 Latin-1 处理。
                if (cp == 1200 || cp == 10000 || cp <= 0) cp = 1252;
                return Encoding.GetEncoding(cp).GetString(d, start, len);
            }
            catch
            {
                return Encoding.Default.GetString(d, start, len);
            }
        }
    }
}

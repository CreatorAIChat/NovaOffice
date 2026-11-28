using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using NovaOffice.IO;

internal static class FormatDump
{
    private static Dictionary<int, int> _counts = new Dictionary<int, int>();

    private static void Main()
    {
        var xls = CfbFile.Open(@"E:\NovaOffice\_legacy\test.xls");
        var wb = xls.GetStream("Workbook", "Book");
        Console.WriteLine("XLS Workbook len=" + wb.Length);
        int p = 0;
        while (p + 4 <= wb.Length)
        {
            int id = BitConverter.ToUInt16(wb, p);
            int len = BitConverter.ToUInt16(wb, p + 2);
            if (id == 0x0085)
            {
                var sb = new StringBuilder();
                for (int i = 0; i < Math.Min(len, 26); i++) sb.Append(wb[p + 4 + i].ToString("X2") + " ");
                Console.WriteLine("BOUNDSHEET len=" + len + " : " + sb);
            }
            else if (id == 0x0042 || id == 0x0022 || id == 0x00FC || id == 0x041E)
                Console.WriteLine("rec " + id.ToString("X4") + " len=" + len);
            if (id == 0x000A) break;
            p += 4 + len;
        }

        var ppt = CfbFile.Open(@"E:\NovaOffice\_legacy\test.ppt");
        var doc = ppt.GetStream("PowerPoint Document");
        Console.WriteLine("PPT doc len=" + doc.Length);
        Walk(doc, 0, doc.Length, 0);
        foreach (var kv in _counts) Console.WriteLine("type " + kv.Key + " count=" + kv.Value);
        Console.WriteLine("---- slide containers");
        WalkFindSlides(doc, 0, doc.Length, 0);
    }

    private static void Walk(byte[] d, int start, int end, int depth)
    {
        if (depth > 20) return;
        int pos = start;
        while (pos + 8 <= end)
        {
            ushort vi = BitConverter.ToUInt16(d, pos);
            int type = BitConverter.ToUInt16(d, pos + 2);
            int len = (int)BitConverter.ToUInt32(d, pos + 4);
            int ds = pos + 8;
            if (ds + len > end || len < 0) break;
            _counts[type] = (_counts.ContainsKey(type) ? _counts[type] : 0) + 1;
            if ((vi & 0xF) == 0xF) Walk(d, ds, ds + len, depth + 1);
            pos = ds + len;
        }
    }

    private static void WalkFindSlides(byte[] d, int start, int end, int depth)
    {
        if (depth > 20) return;
        int pos = start;
        int shown = 0;
        while (pos + 8 <= end && shown < 8)
        {
            ushort vi = BitConverter.ToUInt16(d, pos);
            int type = BitConverter.ToUInt16(d, pos + 2);
            int len = (int)BitConverter.ToUInt32(d, pos + 4);
            int ds = pos + 8;
            if (ds + len > end || len < 0) break;
            if (type == 1006 || type == 1008 || type == 1016 || type == 1007)
            {
                Console.WriteLine("slide-ish type=" + type + " inst=" + (vi >> 4) + " len=" + len + " depth=" + depth);
                shown++;
            }
            if (type == 4000 || type == 4008)
            {
                var txt = type == 4000 ? Encoding.Unicode.GetString(d, ds, Math.Min(len, 80)) : Encoding.Default.GetString(d, ds, Math.Min(len, 80));
                Console.WriteLine("  TEXT type=" + type + " inst=" + (vi >> 4) + " len=" + len + " : " + txt.Replace("\r", "/"));
                shown++;
            }
            if ((vi & 0xF) == 0xF) WalkFindSlides(d, ds, ds + len, depth + 1);
            pos = ds + len;
        }
    }
}

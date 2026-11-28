using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Text;

namespace NovaOffice.Core
{
    /// <summary>零依赖 PDF 写出器：把页面渲染为 JPEG 后嵌入 PDF，用于 Word/Excel/PPT 的“导出 PDF”。</summary>
    public static class PdfExport
    {
        public static void Save(string path, IList<Bitmap> pages, IList<SizeF> pageSizes, string title)
        {
            if (pages == null || pages.Count == 0) throw new ArgumentException("没有可导出的页面。");
            if (pageSizes == null || pageSizes.Count != pages.Count) throw new ArgumentException("页面尺寸不匹配。");

            var objects = new List<byte[]>();
            var pageIds = new List<int>();
            int nextId = 3;
            for (int i = 0; i < pages.Count; i++)
            {
                pageIds.Add(nextId);
                nextId += 3;
            }

            objects.Add(Ascii("<< /Type /Catalog /Pages 2 0 R >>"));
            var kids = new StringBuilder();
            foreach (int id in pageIds) kids.Append(id).Append(" 0 R ");
            objects.Add(Ascii("<< /Type /Pages /Count " + pages.Count + " /Kids [ " + kids.ToString().Trim() + " ] >>"));

            for (int i = 0; i < pages.Count; i++)
            {
                int pageId = pageIds[i];
                int contentId = pageId + 1;
                int imageId = pageId + 2;
                SizeF pt = pageSizes[i];
                float w = pt.Width, h = pt.Height;

                objects.Add(Ascii(string.Format(
                    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {0:0.###} {1:0.###}] " +
                    "/Resources << /XObject << /Im0 {2} 0 R >> >> /Contents {3} 0 R >>",
                    w, h, imageId, contentId)));

                string content = string.Format(
                    "q\n{0:0.###} 0 0 {1:0.###} 0 0 cm\n/Im0 Do\nQ\n", w, h);
                objects.Add(StreamObject(content, null));

                var jpeg = JpegBytes(pages[i], 88L);
                var header = Ascii(string.Format(
                    "<< /Type /XObject /Subtype /Image /Width {0} /Height {1} /ColorSpace /DeviceRGB " +
                    "/BitsPerComponent 8 /Filter /DCTDecode /Length {2} >>",
                    pages[i].Width, pages[i].Height, jpeg.Length));
                objects.Add(StreamObject(null, jpeg, Encoding.ASCII.GetString(header)));
            }

            int infoId = objects.Count + 1;
            objects.Add(Ascii("<< /Title (" + EscapePdf(title ?? "NOVA OFFICE") +
                ") /Producer (NOVA OFFICE " + AppInfo.Version + ") >>"));

            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteAscii(fs, "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
                var offsets = new long[objects.Count + 1];
                for (int i = 0; i < objects.Count; i++)
                {
                    int id = i + 1;
                    offsets[id] = fs.Position;
                    WriteAscii(fs, id + " 0 obj\n");
                    var body = objects[i];
                    fs.Write(body, 0, body.Length);
                    WriteAscii(fs, "\nendobj\n");
                }

                long xref = fs.Position;
                WriteAscii(fs, "xref\n0 " + (objects.Count + 1) + "\n");
                WriteAscii(fs, "0000000000 65535 f \n");
                for (int id = 1; id <= objects.Count; id++)
                    WriteAscii(fs, offsets[id].ToString("0000000000") + " 00000 n \n");
                WriteAscii(fs, "trailer\n<< /Size " + (objects.Count + 1) + " /Root 1 0 R /Info " +
                    infoId + " 0 R >>\nstartxref\n" + xref + "\n%%EOF\n");
            }
        }

        private static byte[] StreamObject(string text, byte[] binary, string header = null)
        {
            if (binary == null)
            {
                var content = Encoding.ASCII.GetBytes("<< /Length " + Encoding.ASCII.GetByteCount(text) + " >>\nstream\n" + text + "endstream");
                return content;
            }
            var h = Encoding.ASCII.GetBytes(header + "\nstream\n");
            var tail = Encoding.ASCII.GetBytes("\nendstream");
            var all = new byte[h.Length + binary.Length + tail.Length];
            Buffer.BlockCopy(h, 0, all, 0, h.Length);
            Buffer.BlockCopy(binary, 0, all, h.Length, binary.Length);
            Buffer.BlockCopy(tail, 0, all, h.Length + binary.Length, tail.Length);
            return all;
        }

        private static byte[] JpegBytes(Bitmap bmp, long quality)
        {
            var codec = ImageCodecInfo.GetImageEncoders();
            ImageCodecInfo jpg = null;
            foreach (var c in codec) if (c.FormatID == ImageFormat.Jpeg.Guid) { jpg = c; break; }
            using (var ep = new EncoderParameters(1))
            {
                ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                using (var ms = new MemoryStream())
                {
                    if (jpg != null) bmp.Save(ms, jpg, ep);
                    else bmp.Save(ms, ImageFormat.Jpeg);
                    return ms.ToArray();
                }
            }
        }

        private static byte[] Ascii(string s) { return Encoding.ASCII.GetBytes(s); }
        private static void WriteAscii(Stream s, string text)
        {
            var b = Encoding.ASCII.GetBytes(text);
            s.Write(b, 0, b.Length);
        }

        private static string EscapePdf(string s)
        {
            return (s ?? "").Replace("\\", "\\\\").Replace("(", "\\(").Replace(")", "\\)");
        }
    }
}

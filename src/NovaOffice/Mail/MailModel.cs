using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace NovaOffice.Mail
{
    public class MailAttachment
    {
        public string Name = "附件";
        public byte[] Data = new byte[0];
        public string Mime = "application/octet-stream";
    }

    /// <summary>最小但可用的 EML 邮件模型：头字段 + 正文 + 附件，支持 UTF-8 Base64 与常见 multipart。</summary>
    public class MailDoc
    {
        public string From = "";
        public string To = "";
        public string Cc = "";
        public string Subject = "";
        public string Body = "";
        public DateTime Date = DateTime.Now;
        public readonly List<MailAttachment> Attachments = new List<MailAttachment>();

        public static MailDoc CreateBlank()
        {
            return new MailDoc { Subject = "未命名邮件", Date = DateTime.Now };
        }

        public string ToEml()
        {
            string boundary = "NOVA_" + Guid.NewGuid().ToString("N");
            var sb = new StringBuilder();
            sb.Append("From: ").Append(From ?? "").Append("\r\n");
            sb.Append("To: ").Append(To ?? "").Append("\r\n");
            if (!string.IsNullOrWhiteSpace(Cc)) sb.Append("Cc: ").Append(Cc).Append("\r\n");
            sb.Append("Subject: ").Append(EncodeHeader(Subject ?? "")).Append("\r\n");
            sb.Append("Date: ").Append(Date.ToString("r", CultureInfo.InvariantCulture)).Append("\r\n");
            sb.Append("MIME-Version: 1.0\r\n");
            sb.Append("Content-Type: multipart/mixed; boundary=\"").Append(boundary).Append("\"\r\n");
            sb.Append("\r\n");
            sb.Append("--").Append(boundary).Append("\r\n");
            sb.Append("Content-Type: text/plain; charset=UTF-8\r\n");
            sb.Append("Content-Transfer-Encoding: base64\r\n\r\n");
            sb.Append(Base64Lines(Encoding.UTF8.GetBytes(Body ?? "")));
            sb.Append("\r\n");
            foreach (var a in Attachments)
            {
                sb.Append("--").Append(boundary).Append("\r\n");
                sb.Append("Content-Type: ").Append(a.Mime ?? "application/octet-stream").Append("; name=\"").Append(EscapeQuoted(a.Name)).Append("\"\r\n");
                sb.Append("Content-Disposition: attachment; filename=\"").Append(EscapeQuoted(a.Name)).Append("\"\r\n");
                sb.Append("Content-Transfer-Encoding: base64\r\n\r\n");
                sb.Append(Base64Lines(a.Data));
                sb.Append("\r\n");
            }
            sb.Append("--").Append(boundary).Append("--\r\n");
            return sb.ToString();
        }

        public static MailDoc FromEml(string text)
        {
            var m = new MailDoc();
            if (text == null) return m;
            string norm = text.Replace("\r\n", "\n");
            int headEnd = norm.IndexOf("\n\n", StringComparison.Ordinal);
            string header = headEnd >= 0 ? norm.Substring(0, headEnd) : norm;
            string body = headEnd >= 0 ? norm.Substring(headEnd + 2) : "";

            var hs = ParseHeaders(header);
            m.From = DecodeHeader(Get(hs, "from"));
            m.To = DecodeHeader(Get(hs, "to"));
            m.Cc = DecodeHeader(Get(hs, "cc"));
            m.Subject = DecodeHeader(Get(hs, "subject"));
            DateTime dt;
            if (DateTime.TryParse(Get(hs, "date"), CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out dt))
                m.Date = dt;

            string ct = Get(hs, "content-type");
            string boundary = BoundaryOf(ct);
            if (string.IsNullOrEmpty(boundary))
                m.Body = DecodeBody(body, Get(hs, "content-transfer-encoding"));
            else
                ParseParts(body, boundary, m);
            if (string.IsNullOrEmpty(m.Body)) m.Body = "";
            return m;
        }

        private static void ParseParts(string body, string boundary, MailDoc m)
        {
            foreach (string part in body.Split(new string[] { "--" + boundary }, StringSplitOptions.None))
            {
                string p = part.TrimStart('\n');
                if (p.StartsWith("--", StringComparison.Ordinal) || p.Length == 0) continue;
                int end = p.IndexOf("\n\n", StringComparison.Ordinal);
                if (end < 0) continue;
                var hs = ParseHeaders(p.Substring(0, end));
                string content = p.Substring(end + 2);
                string disp = Get(hs, "content-disposition");
                string fileName = FileNameOf(disp);
                string type = Get(hs, "content-type");
                string encoding = Get(hs, "content-transfer-encoding");
                if (!string.IsNullOrEmpty(fileName))
                {
                    m.Attachments.Add(new MailAttachment
                    {
                        Name = DecodeHeader(fileName),
                        Mime = type.Split(';')[0].Trim(),
                        Data = DecodeBytes(content, encoding)
                    });
                }
                else if ((type.IndexOf("text/plain", StringComparison.OrdinalIgnoreCase) >= 0 || type.Length == 0)
                    && string.IsNullOrEmpty(m.Body))
                {
                    m.Body = DecodeBody(content, encoding);
                }
            }
        }

        private static Dictionary<string, string> ParseHeaders(string header)
        {
            var map = new Dictionary<string, string>();
            string[] lines = header.Split('\n');
            string last = null;
            foreach (string raw in lines)
            {
                string line = raw;
                if ((line.StartsWith(" ") || line.StartsWith("\t")) && last != null)
                {
                    map[last] = map[last] + " " + line.Trim();
                    continue;
                }
                int c = line.IndexOf(':');
                if (c <= 0) continue;
                last = line.Substring(0, c).Trim().ToLowerInvariant();
                map[last] = line.Substring(c + 1).Trim();
            }
            return map;
        }

        private static string Get(Dictionary<string, string> h, string key)
        {
            string v;
            return h.TryGetValue(key, out v) ? v : "";
        }

        private static string BoundaryOf(string contentType)
        {
            var m = Regex.Match(contentType ?? "", "boundary=\"?([^\";]+)\"?", RegexOptions.IgnoreCase);
            return m.Success ? m.Groups[1].Value.Trim() : "";
        }

        private static string FileNameOf(string disposition)
        {
            var m = Regex.Match(disposition ?? "", "filename=\"?([^\";]+)\"?", RegexOptions.IgnoreCase);
            return m.Success ? m.Groups[1].Value.Trim() : "";
        }

        private static string DecodeHeader(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return Regex.Replace(s, "=\\?UTF-8\\?B\\?([^?]+)\\?=", mm =>
            {
                try { return Encoding.UTF8.GetString(Convert.FromBase64String(mm.Groups[1].Value)); }
                catch { return mm.Value; }
            }, RegexOptions.IgnoreCase);
        }

        private static string EncodeHeader(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            bool ascii = true;
            foreach (char c in s) if (c > 127 || c == '=' || c == '?') { ascii = false; break; }
            if (ascii) return s;
            return "=?UTF-8?B?" + Convert.ToBase64String(Encoding.UTF8.GetBytes(s)) + "?=";
        }

        private static string DecodeBody(string body, string encoding)
        {
            byte[] b = DecodeBytes(body, encoding);
            return Encoding.UTF8.GetString(b);
        }

        private static byte[] DecodeBytes(string body, string encoding)
        {
            string e = (encoding ?? "").Trim().ToLowerInvariant();
            if (e.Contains("base64"))
            {
                string clean = Regex.Replace(body, "[^A-Za-z0-9+/=]", "");
                try { return Convert.FromBase64String(clean); } catch { return new byte[0]; }
            }
            if (e.Contains("quoted-printable"))
            {
                string s = body.Replace("=\n", "").Replace("=\r\n", "");
                s = Regex.Replace(s, "=([0-9A-Fa-f]{2})", mm => ((char)Convert.ToInt32(mm.Groups[1].Value, 16)).ToString());
                return Encoding.UTF8.GetBytes(s);
            }
            return Encoding.UTF8.GetBytes(body);
        }

        private static string Base64Lines(byte[] data)
        {
            if (data == null || data.Length == 0) return "";
            string b = Convert.ToBase64String(data);
            var sb = new StringBuilder();
            for (int i = 0; i < b.Length; i += 76)
                sb.Append(b, i, Math.Min(76, b.Length - i)).Append("\r\n");
            return sb.ToString();
        }

        private static string EscapeQuoted(string s)
        {
            return (s ?? "").Replace("\\", "\\\\").Replace("\"", "\\\"");
        }
    }
}

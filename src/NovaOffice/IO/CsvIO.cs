using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using NovaOffice.Sheet;

namespace NovaOffice.IO
{
    /// <summary>CSV / TSV 原生读写，不依赖 Excel。</summary>
    public static class CsvIO
    {
        public static Workbook Load(string path)
        {
            byte[] bytes;
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                bytes = new byte[fs.Length];
                int read = 0;
                while (read < bytes.Length)
                {
                    int n = fs.Read(bytes, read, bytes.Length - read);
                    if (n <= 0) break;
                    read += n;
                }
                if (read != bytes.Length) Array.Resize(ref bytes, read);
            }

            string text = Decode(bytes);
            var rows = Parse(text);
            var wb = new Workbook();
            var sh = new SheetModel { Name = Path.GetFileNameWithoutExtension(path) };
            if (string.IsNullOrEmpty(sh.Name)) sh.Name = "Sheet1";
            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                for (int c = 0; c < row.Count; c++)
                {
                    if (row[c].Length == 0) continue;
                    sh.SetRaw(r, c, row[c]);
                }
            }
            wb.Sheets.Add(sh);
            wb.Active = 0;
            return wb;
        }

        public static void Save(Workbook wb, string path)
        {
            var sh = wb.Current;
            var calc = new CalcEngine(wb);
            char delim = path.EndsWith(".tsv", StringComparison.OrdinalIgnoreCase) ? '\t' : ',';
            var sb = new StringBuilder();
            int rows = Math.Max(0, sh.UsedRows);
            int cols = Math.Max(0, sh.UsedCols);
            for (int r = 0; r <= rows; r++)
            {
                var line = new StringBuilder();
                for (int c = 0; c <= cols; c++)
                {
                    if (c > 0) line.Append(delim);
                    var cell = sh.Peek(r, c);
                    string v = "";

                    if (cell != null && !string.IsNullOrEmpty(cell.Raw))
                    {
                        if (cell.Raw[0] == '=') v = calc.Display(sh, r, c);
                        else if (cell.Style.NumFmt > 0)
                        {
                            double d;
                            if (double.TryParse(cell.Raw, System.Globalization.NumberStyles.Any,
                                System.Globalization.CultureInfo.InvariantCulture, out d))
                                v = SheetUtil.Number(d, cell.Style.NumFmt);
                            else v = cell.Raw;
                        }
                        else v = cell.Raw;
                    }
                    line.Append(Escape(v, delim));
                }
                sb.AppendLine(line.ToString());
            }

            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
        }

        private static string Escape(string v, char delim)
        {
            if (v == null) return "";
            bool need = v.IndexOf(delim) >= 0 || v.IndexOf('"') >= 0 || v.IndexOf('\n') >= 0 || v.IndexOf('\r') >= 0;
            if (!need) return v;
            return "\"" + v.Replace("\"", "\"\"") + "\"";
        }

        private static string Decode(byte[] b)
        {
            if (b.Length >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF)
                return Encoding.UTF8.GetString(b, 3, b.Length - 3);
            try
            {
                var strict = new UTF8Encoding(false, true);
                return strict.GetString(b);
            }
            catch
            {
                try { return Encoding.GetEncoding(936).GetString(b); }
                catch { return Encoding.Default.GetString(b); }
            }
        }

        private static List<List<string>> Parse(string text)
        {
            char delim = DetectDelimiter(text);
            var rows = new List<List<string>>();
            var row = new List<string>();
            var field = new StringBuilder();
            bool quoted = false;

            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (quoted)
                {
                    if (c == '"')
                    {
                        if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                        else quoted = false;
                    }
                    else field.Append(c);
                    continue;
                }

                if (c == '"' && field.Length == 0) { quoted = true; continue; }
                if (c == delim) { row.Add(field.ToString()); field.Length = 0; continue; }
                if (c == '\r')
                {
                    if (i + 1 < text.Length && text[i + 1] == '\n') i++;
                    row.Add(field.ToString()); field.Length = 0;
                    rows.Add(row); row = new List<string>();
                    continue;
                }
                if (c == '\n')
                {
                    row.Add(field.ToString()); field.Length = 0;
                    rows.Add(row); row = new List<string>();
                    continue;
                }
                field.Append(c);
            }
            if (field.Length > 0 || row.Count > 0) { row.Add(field.ToString()); rows.Add(row); }
            return rows;
        }

        private static char DetectDelimiter(string text)
        {
            int comma = 0, tab = 0, semi = 0;
            bool quoted = false;
            for (int i = 0; i < text.Length && text[i] != '\n'; i++)
            {
                char c = text[i];
                if (c == '"') quoted = !quoted;
                else if (!quoted)
                {
                    if (c == ',') comma++;
                    else if (c == '\t') tab++;
                    else if (c == ';') semi++;
                }
            }
            if (tab >= comma && tab >= semi && tab > 0) return '\t';
            if (semi > comma) return ';';
            return ',';
        }
    }
}

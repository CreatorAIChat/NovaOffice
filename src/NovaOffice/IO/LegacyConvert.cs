using System;
using System.IO;
using NovaOffice.Doc;
using NovaOffice.Slide;
using NovaOffice.Sheet;

namespace NovaOffice.IO
{
    /// <summary>
    /// 旧格式原生导入。完全由本程序解析 doc / xls / ppt / rtf / csv，
    /// 不调用 Microsoft Office、WPS 或任何外部转换器。
    /// 导入后统一转成内存模型，再写成 OOXML 临时文件交给现有编辑器。
    /// </summary>
    public static class LegacyConvert
    {
        public static bool IsLegacy(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".doc" || ext == ".xls" || ext == ".ppt" || ext == ".rtf" || ext == ".csv" || ext == ".tsv";
        }

        public static string Convert(string path, out string error)
        {
            error = null;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            string dir = Path.Combine(Path.GetTempPath(), "NovaOffice");
            try { Directory.CreateDirectory(dir); } catch { }
            string stamp = DateTime.Now.ToString("yyyyMMddHHmmss") + "_" + Guid.NewGuid().ToString("N").Substring(0, 8);

            try
            {
                if (ext == ".doc")
                {
                    var model = DocReader.Load(path);
                    string target = Path.Combine(dir, "nova_" + stamp + ".docx");
                    DocxIO.Save(model, target);
                    return target;
                }
                if (ext == ".xls")
                {
                    var wb = XlsReader.Load(path);
                    string target = Path.Combine(dir, "nova_" + stamp + ".xlsx");
                    XlsxIO.Save(wb, target);
                    return target;
                }
                if (ext == ".ppt")
                {
                    var deck = PptReader.Load(path);
                    string target = Path.Combine(dir, "nova_" + stamp + ".pptx");
                    PptxIO.Save(deck, target);
                    return target;
                }
                if (ext == ".rtf")
                {
                    var model = RtfReader.Load(path);
                    string target = Path.Combine(dir, "nova_" + stamp + ".docx");
                    DocxIO.Save(model, target);
                    return target;
                }
                if (ext == ".csv" || ext == ".tsv")
                {
                    var wb = CsvIO.Load(path);
                    string target = Path.Combine(dir, "nova_" + stamp + ".xlsx");
                    XlsxIO.Save(wb, target);
                    return target;
                }
            }
            catch (Exception ex)
            {
                error = "无法解析该文件：" + ex.Message
                    + "\n\n文件可能已加密、损坏，或使用了暂不支持的旧版子格式。";
                return null;
            }

            error = "暂不支持该格式：" + ext;
            return null;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using NovaOffice.Ai;
using NovaOffice.Core;

namespace NovaOffice.Resources
{
    public class TemplateItem
    {
        public string Id;
        public string Title;
        public string Description;
        public string Kind;          // PPT / DOC / XLS
        public string Category;
        public string SourceName;
        public string SourceUrl;
        public string DownloadUrl;
        public string CoverUrl;
        public List<string> PreviewUrls = new List<string>();
        public string License;
        public string Attribution;
        public string Tags;
        public int Pages;
        public bool Remote;

        public string KindLabel
        {
            get
            {
                if (Kind == "DOC") return "DOCX";
                if (Kind == "XLS") return "XLSX";
                return "PPTX";
            }
        }

        public string PagesLabel
        {
            get { return Pages > 0 ? Pages + Lang.S(" 页") : Lang.S("模板"); }
        }

        public string FileName
        {
            get
            {
                string baseName = string.IsNullOrWhiteSpace(Title) ? "nova-template" : Title.Trim();
                foreach (char c in Path.GetInvalidFileNameChars()) baseName = baseName.Replace(c, '-');
                baseName = baseName.Replace(' ', '-');
                if (baseName.Length > 70) baseName = baseName.Substring(0, 70);
                string ext = Kind == "DOC" ? ".docx" : (Kind == "XLS" ? ".xlsx" : ".pptx");
                return baseName + ext;
            }
        }
    }

    public class DomesticSource
    {
        public string Name;
        public string Url;
        public string Description;
        public string License;
        public string Badge;

        public DomesticSource(string name, string url, string description, string license, string badge)
        {
            Name = name; Url = url; Description = description; License = license; Badge = badge;
        }
    }

    /// <summary>
    /// 模板目录：内置精选 DOCX/XLSX + 运行时拉取在线 PPTX 索引。
    /// 不把第三方模板文件预打包进安装包；只保存元数据与来源，点击时实时下载。
    /// </summary>
    public static class TemplateCatalog
    {
        public const string RemoteIndex = "https://cdn.jsdelivr.net/gh/ai-ppt-template/free-ppt-template@main/index.json";
        public const string RemoteIndexFallback = "https://raw.githubusercontent.com/ai-ppt-template/free-ppt-template/main/index.json";
        public const string RemoteLicense = "CC BY 4.0 · 署名：Templates by ppttemplate.ai (CC BY 4.0)";

        private static List<TemplateItem> _builtIn;
        private static List<DomesticSource> _domestic;

        private static string CacheDir
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice", "catalog");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static string IndexCachePath { get { return Path.Combine(CacheDir, "template-index.json"); } }

        public static List<DomesticSource> Domestic
        {
            get
            {
                if (_domestic == null)
                {
                    _domestic = new List<DomesticSource>();
                    _domestic.Add(new DomesticSource("第一PPT", "https://www.1ppt.com/",
                        "国内老牌免费 PPT 模板站，更新快、分类全；免费下载，附件多为 RAR。",
                        "站点免费下载；具体模板请以详情页版权说明为准。", "国内"));
                    _domestic.Add(new DomesticSource("51PPT 模板网", "https://www.51pptmoban.com/",
                        "国内免费 PPT 模板与背景素材站，无需注册，提供 PPTX 模板。",
                        "站点免费下载；具体模板请以详情页版权说明为准。", "国内"));
                    _domestic.Add(new DomesticSource("OfficePLUS", "https://www.officeplus.cn/?cat=ppt&order=1",
                        "微软 Office 官方模板社区，含大量中文商务、总结、答辩版式。",
                        "免费与会员内容并存；免费模板登录后可下载。", "国内"));
                    _domestic.Add(new DomesticSource("优品 PPT", "http://www.ypppt.com/",
                        "国内免费 PPT 模板站，覆盖总结、商务、教育、节日等场景。",
                        "站点免费下载；具体模板请以详情页版权说明为准。", "国内"));
                    _domestic.Add(new DomesticSource("PresentationGO", "https://www.presentationgo.com/",
                        "国际免费 PPT 模板库，3,000+ 版式，可直接下载 PPTX / Google Slides。",
                        "免费可商用，默认需署名 PresentationGO；不可转售模板本身。", "国际"));
                }
                return _domestic;
            }
        }

        public static List<TemplateItem> BuiltIn
        {
            get
            {
                if (_builtIn == null) _builtIn = BuildBuiltIn();
                return _builtIn;
            }
        }

        private static List<TemplateItem> BuildBuiltIn()
        {
            var list = new List<TemplateItem>();
            string v = "https://www.vertex42.com/";
            string license = "免费私人使用（Private Use），不可再分发或转售模板文件本身。";

            list.Add(NewDoc("sales-invoice-xlsx", "销售发票 Excel 模板",
                "带公式的销售发票，可自动计算行小计、税额与合计；适合小微企业与自由职业者。",
                "XLS", "财务 / 发票", "Vertex42", v + "ExcelTemplates/sales-invoice-template.html",
                v + "Files/exclusive/sales-invoice.xlsx",
                "https://cdn.vertex42.com/ExcelTemplates/Images/sales-invoice-template.png", license, "Vertex42.com"));
            list.Add(NewDoc("simple-weekly-schedule-xlsx", "简洁周计划表",
                "一周七天横向排布，含时间块与备注列；打印或直接在 NOVA 表格中改造成团队排班表。",
                "XLS", "计划 / 排班", "Vertex42", v + "ExcelTemplates/weekly-schedule.html",
                v + "Files/exclusive/simple-weekly-schedule.xlsx", null, license, "Vertex42.com"));
            list.Add(NewDoc("weekly-schedule-xlsx", "周计划（带时间段）",
                "按时间段拆分的周计划模板，适合课程表、门店排班与个人时间管理。",
                "XLS", "计划 / 排班", "Vertex42", v + "ExcelTemplates/weekly-schedule.html",
                v + "Files/exclusive/weekly-schedule.xlsx", null, license, "Vertex42.com"));
            list.Add(NewDoc("biweekly-work-schedule-xlsx", "双周工作排班表",
                "两周排班视图，含人员、班次与工时统计，适合值班表与轮班管理。",
                "XLS", "计划 / 排班", "Vertex42", v + "ExcelTemplates/work-schedule-template.html",
                v + "Files/exclusive/biweekly-work-schedule.xlsx", null, license, "Vertex42.com"));
            list.Add(NewDoc("employee-timesheet-xlsx", "员工工时表",
                "记录上下班、休息与每日工时，自动汇总常规工时与加班时间。",
                "XLS", "人事 / 工时", "Vertex42", v + "ExcelTemplates/excel-timesheet.html",
                v + "Files/exclusive/employee-timesheet.xlsx", null, license, "Vertex42.com"));
            list.Add(NewDoc("money-manager-xlsx", "个人收支管理表",
                "月度收入、支出、分类预算与结余汇总，适合家庭记账与个人财务复盘。",
                "XLS", "财务 / 记账", "Vertex42", v + "ExcelTemplates/money-management-template.html",
                v + "Files/exclusive/money-manager-2.xlsx", null, license, "Vertex42.com"));

            list.Add(NewDoc("simple-weekly-schedule-docx", "简洁周计划 Word 模板",
                "一页式周计划，含每日重点、待办与周末复盘区；可直接打印或改成工作周报。",
                "DOC", "计划 / 周报", "Vertex42", v + "ExcelTemplates/weekly-schedule.html",
                v + "WordTemplates/files/simple-weekly-schedule.docx",
                "https://cdn.vertex42.com/WordTemplates/images/simple-weekly-schedule-for-word.png", license, "Vertex42.com"));
            list.Add(NewDoc("basic-invoice-docx", "基础发票 Word 模板",
                "简洁的 Word 发票版式，含开票方、客户、明细与合计；适合没有 Excel 的场景。",
                "DOC", "财务 / 发票", "Vertex42", v + "WordTemplates/invoice-template-for-word.html",
                v + "WordTemplates/files/basic-invoice.docx",
                "https://cdn.vertex42.com/WordTemplates/images/word-invoice-template.png", license, "Vertex42.com"));
            list.Add(NewDoc("business-plan-docx", "商业计划书 Word 模板",
                "覆盖执行摘要、市场分析、产品、运营、财务与融资的结构化商业计划书。",
                "DOC", "商业 / 计划书", "Vertex42", v + "WordTemplates/business-plan-template.html",
                v + "WordTemplates/files/business-plan-template.docx", null, license, "Vertex42.com"));
            list.Add(NewDoc("bill-of-sale-docx", "车辆买卖契约 Word 模板",
                "车辆买卖双方信息、车况、成交价与交付条款的一页式契约模板。",
                "DOC", "合同 / 车辆", "Vertex42", v + "WordTemplates/bill-of-sale-template.html",
                v + "WordTemplates/files/car-bill-of-sale.docx", null, license, "Vertex42.com"));

            return list;
        }

        private static TemplateItem NewDoc(string id, string title, string desc, string kind, string category,
            string source, string page, string download, string cover, string license, string attribution)
        {
            return new TemplateItem
            {
                Id = id,
                Title = title,
                Description = desc,
                Kind = kind,
                Category = category,
                SourceName = source,
                SourceUrl = page,
                DownloadUrl = download,
                CoverUrl = cover,
                License = license,
                Attribution = attribution,
                Remote = false
            };
        }

        /// <summary>读取在线索引：优先本地缓存（24 小时内），否则 jsDelivr / GitHub raw。</summary>
        public static List<TemplateItem> LoadRemote(bool forceRefresh, out string error)
        {
            error = null;
            string json = null;
            try
            {
                if (!forceRefresh && File.Exists(IndexCachePath))
                {
                    var fi = new FileInfo(IndexCachePath);
                    if (fi.Length > 100000 && (DateTime.Now - fi.LastWriteTimeUtc).TotalHours < 24)
                        json = File.ReadAllText(IndexCachePath, Encoding.UTF8);
                }
            }
            catch { }

            if (json == null)
            {
                try
                {
                    json = Http.GetString(RemoteIndex);
                    File.WriteAllText(IndexCachePath, json, Encoding.UTF8);
                }
                catch (Exception e1)
                {
                    try
                    {
                        json = Http.GetString(RemoteIndexFallback);
                        File.WriteAllText(IndexCachePath, json, Encoding.UTF8);
                    }
                    catch (Exception e2)
                    {
                        error = "在线模板索引加载失败：" + e1.Message + " / " + e2.Message;
                        try
                        {
                            if (File.Exists(IndexCachePath))
                                json = File.ReadAllText(IndexCachePath, Encoding.UTF8);
                        }
                        catch { }
                    }
                }
            }

            var list = new List<TemplateItem>();
            if (json == null) return list;
            try
            {
                var arr = AiJson.Arr(AiJson.Parse(json));
                if (arr == null) throw new FormatException("模板索引格式不正确");
                foreach (var o in arr)
                {
                    var d = AiJson.Obj(o);
                    if (d == null) continue;
                    string type = AiJson.Str(d, "template_type");
                    // 在线索引中的附件统一为 PPTX；document / spreadsheet 只是版式用途，不能伪装成 DOCX/XLSX。
                    string kind = "PPT";
                    string cat = AiJson.Str(d, "category_name", "演示模板");
                    if (type == "document") cat += " · 文档版式";
                    else if (type == "spreadsheet") cat += " · 表格版式";
                    var item = new TemplateItem
                    {
                        Id = "web-" + AiJson.Str(d, "slug"),
                        Title = AiJson.Str(d, "title"),
                        Description = AiJson.Str(d, "description"),
                        Kind = kind,
                        Category = cat,
                        SourceName = "ppttemplate.ai",
                        SourceUrl = AiJson.Str(d, "url"),
                        DownloadUrl = AiJson.Str(d, "pptx_url"),
                        CoverUrl = AiJson.Str(d, "cover"),
                        License = RemoteLicense,
                        Attribution = "Templates by ppttemplate.ai (CC BY 4.0)",
                        Tags = string.Join(" · ", AiJson.Strings(d, "tags")),
                        Remote = true
                    };
                    foreach (var pv in AiJson.Strings(d, "preview_urls")) item.PreviewUrls.Add(pv);
                    if (d.ContainsKey("slide_count") && d["slide_count"] is double)
                        item.Pages = (int)(double)d["slide_count"];
                    bool trusted = !string.IsNullOrEmpty(item.DownloadUrl)
                        && item.DownloadUrl.StartsWith("https://cdn.ppttemplate.ai/", StringComparison.OrdinalIgnoreCase)
                        && !string.IsNullOrEmpty(item.CoverUrl)
                        && item.CoverUrl.StartsWith("https://cdn.ppttemplate.ai/", StringComparison.OrdinalIgnoreCase);
                    if (trusted && !string.IsNullOrWhiteSpace(item.Title) && !string.IsNullOrWhiteSpace(item.DownloadUrl))
                        list.Add(item);
                }
            }
            catch (Exception ex)
            {
                error = "在线模板索引解析失败：" + ex.Message;
            }
            return list;
        }

        public static string CacheFileFor(TemplateItem item)
        {
            string ext = item.Kind == "DOC" ? ".docx" : (item.Kind == "XLS" ? ".xlsx" : ".pptx");
            string id = item.Id ?? item.Title ?? "template";
            string safe = IdSafe(id);
            return Path.Combine(CacheDir, safe + ext);
        }

        private static string IdSafe(string text)
        {
            var sb = new StringBuilder();
            foreach (char c in text)
                sb.Append(char.IsLetterOrDigit(c) || c == '-' || c == '_' ? c : '-');
            string s = sb.ToString();
            if (s.Length > 80) s = s.Substring(0, 80);
            return s.Length == 0 ? "template" : s;
        }

        public static string LicenseSidecarText(TemplateItem item)
        {
            return "NOVA OFFICE 模板来源与许可\n"
                + "==================================================\n"
                + "模板：" + item.Title + "\n"
                + "格式：" + item.KindLabel + "\n"
                + "来源：" + item.SourceName + "\n"
                + "来源页：" + item.SourceUrl + "\n"
                + "下载地址：" + item.DownloadUrl + "\n\n"
                + "许可：" + item.License + "\n"
                + "署名：" + item.Attribution + "\n\n"
                + "提示：第三方模板的版权归原作者/站点所有。NOVA OFFICE 只提供检索、预览与下载入口，\n"
                + "不会把模板文件打包进安装包，也不对模板的适销性或特定用途作担保。\n";
        }
    }

    /// <summary>极简 HTTP 工具，统一 UA、TLS 1.2 与超时。</summary>
    public static class Http
    {
        static Http()
        {
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; } catch { }
        }

        public static string GetString(string url)
        {
            var req = MakeRequest(url);
            using (var resp = (HttpWebResponse)req.GetResponse())
            using (var stream = resp.GetResponseStream())
            using (var reader = new StreamReader(stream, Encoding.UTF8))
                return reader.ReadToEnd();
        }

        public static byte[] GetBytes(string url)
        {
            var req = MakeRequest(url);
            using (var resp = (HttpWebResponse)req.GetResponse())
            {
                if (resp.ContentLength > 80 * 1024 * 1024) throw new IOException("文件超过 80 MB，已取消下载");
                using (var stream = resp.GetResponseStream())
                using (var ms = new MemoryStream())
                {
                    byte[] buf = new byte[8192];
                    int n;
                    while ((n = stream.Read(buf, 0, buf.Length)) > 0)
                    {
                        ms.Write(buf, 0, n);
                        if (ms.Length > 80 * 1024 * 1024) throw new IOException("文件超过 80 MB，已取消下载");
                    }
                    return ms.ToArray();
                }
            }
        }

        private static WebRequest MakeRequest(string url)
        {
            var req = (HttpWebRequest)WebRequest.Create(url);
            req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) NovaOffice/1.3";
            req.Accept = "*/*";
            req.Timeout = 20000;
            req.ReadWriteTimeout = 30000;
            req.KeepAlive = false;
            return req;
        }

        public static string Sha1(string text)
        {
            using (var sha = SHA1.Create())
            {
                byte[] h = sha.ComputeHash(Encoding.UTF8.GetBytes(text ?? ""));
                var sb = new StringBuilder();
                foreach (byte b in h) sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }
    }
}

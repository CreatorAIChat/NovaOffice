using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace NovaOffice.Core
{
    public class LanguageInfo
    {
        public string Code;
        public string Name;
        public string Native;

        public LanguageInfo(string code, string name, string native)
        {
            Code = code; Name = name; Native = native;
        }

        public override string ToString()
        {
            return Native;
        }
    }

    /// <summary>
    /// 界面语言。只翻译“应用界面”，不改文档正文、文件名或用户输入。
    /// 内置简体中文 / English / 繁體中文；也支持在 lang 目录放 .lng 文本扩展。
    /// 切换后触发 Changed，主窗体即时重建 Ribbon、启动页和状态栏，无需重启。
    /// </summary>
    public static class Lang
    {
        private const string ZhCN = "zh-CN";
        private const string EnUS = "en-US";
        private const string ZhTW = "zh-TW";

        private static readonly Dictionary<string, Dictionary<string, string>> Packs =
            new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

        private static readonly List<LanguageInfo> Languages = new List<LanguageInfo>();
        private static string _code = ZhCN;

        public static event Action Changed;

        static Lang()
        {
            BuildBuiltIn();
            LoadExternalPacks();
            _code = LoadSavedCode();
            Theme.SetUiLanguage(_code);
        }

        public static string Code { get { return _code; } }

        public static LanguageInfo Current
        {
            get
            {
                foreach (var l in Languages)
                    if (string.Equals(l.Code, _code, StringComparison.OrdinalIgnoreCase)) return l;
                return Languages.Count > 0 ? Languages[0] : new LanguageInfo(ZhCN, "Chinese", "简体中文");
            }
        }

        public static string NativeName { get { return Current.Native; } }

        public static List<LanguageInfo> Available
        {
            get
            {
                var list = new List<LanguageInfo>();
                foreach (var l in Languages) list.Add(l);
                return list;
            }
        }

        public static bool Set(string code)
        {
            if (string.IsNullOrEmpty(code)) return false;
            LanguageInfo found = null;
            foreach (var l in Languages)
                if (string.Equals(l.Code, code, StringComparison.OrdinalIgnoreCase)) { found = l; break; }
            if (found == null) return false;
            if (string.Equals(_code, found.Code, StringComparison.OrdinalIgnoreCase)) return false;
            _code = found.Code;
            SaveCode(_code);
            Theme.SetUiLanguage(_code);
            if (Changed != null) Changed();
            return true;
        }

        /// <summary>以中文界面原句为资源键翻译；缺失时回退中文，保证永远不会出现空白。</summary>
        public static string S(string zh)
        {
            if (string.IsNullOrEmpty(zh)) return zh ?? "";
            if (string.Equals(_code, ZhCN, StringComparison.OrdinalIgnoreCase)) return zh;
            if (string.Equals(_code, ZhTW, StringComparison.OrdinalIgnoreCase)) return ToTraditional(zh);

            Dictionary<string, string> pack;
            if (Packs.TryGetValue(_code, out pack))
            {
                string value;
                if (pack.TryGetValue(zh, out value) && !string.IsNullOrEmpty(value)) return value;
            }
            // 非中文语言缺词时先回退英文，避免界面夹生中文。
            if (!string.Equals(_code, EnUS, StringComparison.OrdinalIgnoreCase))
            {
                Dictionary<string, string> en;
                if (Packs.TryGetValue(EnUS, out en))
                {
                    string value;
                    if (en.TryGetValue(zh, out value) && !string.IsNullOrEmpty(value)) return value;
                }
            }
            return zh;
        }

        /// <summary>翻译后再 string.Format，用于含数量、百分比的动态文案。</summary>
        public static string F(string zh, params object[] args)
        {
            string fmt = S(zh);
            try { return string.Format(fmt, args); }
            catch { return fmt; }
        }

        private static string LoadSavedCode()
        {
            try
            {
                string p = StorePath;
                if (File.Exists(p))
                {
                    string code = File.ReadAllText(p, Encoding.UTF8).Trim();
                    if (Exists(code)) return code;
                }
            }
            catch { }
            return DetectCulture();
        }

        private static bool Exists(string code)
        {
            if (string.IsNullOrEmpty(code)) return false;
            foreach (var l in Languages)
                if (string.Equals(l.Code, code, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static string DetectCulture()
        {
            try
            {
                string name = CultureInfo.CurrentUICulture.Name;
                if (name.StartsWith("zh", StringComparison.OrdinalIgnoreCase))
                {
                    if (name.IndexOf("Hant", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("TW", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("HK", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("MO", StringComparison.OrdinalIgnoreCase) >= 0)
                        return ZhTW;
                    return ZhCN;
                }
                if (name.StartsWith("en", StringComparison.OrdinalIgnoreCase)) return EnUS;
                if (name.StartsWith("ru", StringComparison.OrdinalIgnoreCase)) return "ru-RU";
                if (name.StartsWith("ja", StringComparison.OrdinalIgnoreCase)) return "ja-JP";
                if (name.StartsWith("ko", StringComparison.OrdinalIgnoreCase)) return "ko-KR";
                if (name.StartsWith("de", StringComparison.OrdinalIgnoreCase)) return "de-DE";
                if (name.StartsWith("fr", StringComparison.OrdinalIgnoreCase)) return "fr-FR";
                if (name.StartsWith("ar", StringComparison.OrdinalIgnoreCase)) return "ar-SA";
                if (name.StartsWith("pt", StringComparison.OrdinalIgnoreCase)) return "pt-BR";
            }
            catch { }
            // 默认给中文；用户可在关于页里一键切换。
            return ZhCN;
        }

        private static string StorePath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return Path.Combine(dir, "language.txt");
            }
        }

        private static void SaveCode(string code)
        {
            try { File.WriteAllText(StorePath, code, Encoding.UTF8); } catch { }
        }

        private static void BuildBuiltIn()
        {
            Languages.Add(new LanguageInfo(ZhCN, "Simplified Chinese", "简体中文"));
            Languages.Add(new LanguageInfo(EnUS, "English", "English"));
            Languages.Add(new LanguageInfo(ZhTW, "Traditional Chinese", "繁體中文"));

            Packs[ZhCN] = new Dictionary<string, string>(StringComparer.Ordinal);
            Packs[ZhTW] = new Dictionary<string, string>(StringComparer.Ordinal);

            var en = new Dictionary<string, string>(StringComparer.Ordinal);
            Packs[EnUS] = en;

            // ---- 外壳 / 启动页 ----
            Add(en, "开始", "Start");
            Add(en, "桌面办公套件 · 手绘界面", "Desktop office suite · hand-drawn UI");
            Add(en, "文字 · 表格 · 演示 · 模板 · AI", "Docs · Sheets · Slides · Templates · AI");
            Add(en, "GDI+ 全自绘 UI", "GDI+ fully custom UI");
            Add(en, "新建文档、调用命令，或从在线模板库挑选一个现成版式。",
                "Create a document, run a command, or start from an online template.");
            Add(en, "文字文档", "Document");
            Add(en, "写报告 / 排版 / 导出 DOCX", "Reports / layout / export DOCX");
            Add(en, "电子表格", "Spreadsheet");
            Add(en, "数据录入 / 公式 / XLSX", "Data entry / formulas / XLSX");
            Add(en, "演示文稿", "Presentation");
            Add(en, "幻灯片编排 / 放映 / PPTX", "Slide design / present / PPTX");
            Add(en, "打开本地文件", "Open local file");
            Add(en, "AI 创作", "AI Studio");
            Add(en, "模板库", "Templates");
            Add(en, "在线预览 PPTX / DOCX / XLSX 模板，下载后可立即在 NOVA 中编辑。",
                "Preview PPTX / DOCX / XLSX templates online, then edit them in NOVA right after download.");
            Add(en, "最近使用", "Recent");
            Add(en, "暂无最近文件 —— 新建、AI 创作或模板库都能立刻开始。",
                "No recent files — start with New, AI Studio or Templates.");
            Add(en, "Ctrl+K 快捷命令   ·   Ctrl+Shift+T 模板库   ·   拖拽文件到窗口也可打开",
                "Ctrl+K commands · Ctrl+Shift+T templates · drop a file to open");
            Add(en, "就绪", "Ready");
            Add(en, "套件设置", "Suite settings");
            Add(en, "界面放大 +10%", "UI scale +10%");
            Add(en, "界面缩小 -10%", "UI scale −10%");
            Add(en, "界面缩放恢复 100%", "Reset UI scale to 100%");
            Add(en, "当前 ", "Current ");
            Add(en, " · 仅放大界面，不改文档字号", " · UI only; document text is unchanged");
            Add(en, "桌面右键新建", "Explorer “New” menu");
            Add(en, "在桌面 / 资源管理器中新建 NOVA 文档", "Create NOVA documents from Explorer");
            Add(en, "重建空白模板", "Rebuild blank templates");
            Add(en, "写入 Templates 目录", "Write into the Templates folder");
            Add(en, "打开程序目录", "Open application folder");
            Add(en, "关于 NOVA Office", "About NOVA Office");
            Add(en, "关于 / 语言 / MIT", "About / Language / MIT");
            Add(en, "自然语言生成可编辑文档", "Generate editable documents from natural language");
            Add(en, "全球免费 PPTX / DOCX / XLSX · Ctrl+Shift+T", "Free PPTX / DOCX / XLSX worldwide · Ctrl+Shift+T");
            Add(en, "搜索并执行任意命令 · Ctrl+K", "Search and run any command · Ctrl+K");

            // ---- Ribbon 标签 / 分组 ----
            Add(en, "插入", "Insert");
            Add(en, "视图", "View");
            Add(en, "数据", "Data");
            Add(en, "放映", "Present");
            Add(en, "文件", "File");
            Add(en, "历史", "History");
            Add(en, "字符", "Font");
            Add(en, "段落", "Paragraph");
            Add(en, "表格", "Table");
            Add(en, "资源", "Resources");
            Add(en, "智能", "AI");
            Add(en, "工具", "Tools");
            Add(en, "格式", "Format");
            Add(en, "对齐", "Alignment");
            Add(en, "计算", "Calculate");
            Add(en, "合并", "Merge");
            Add(en, "行", "Rows");
            Add(en, "列", "Columns");
            Add(en, "窗格", "Panes");
            Add(en, "对象", "Objects");
            Add(en, "媒体", "Media");
            Add(en, "页面", "Slides");
            Add(en, "排列", "Arrange");

            // ---- Ribbon 按钮 ----
            Add(en, "新建", "New");
            Add(en, "打开", "Open");
            Add(en, "保存", "Save");
            Add(en, "撤销", "Undo");
            Add(en, "重做", "Redo");
            Add(en, "加粗", "Bold");
            Add(en, "斜体", "Italic");
            Add(en, "下划线", "Underline");
            Add(en, "字号-", "Font −");
            Add(en, "字号+", "Font +");
            Add(en, "左对齐", "Align left");
            Add(en, "居中", "Center");
            Add(en, "右对齐", "Align right");
            Add(en, "项目符号", "Bullets");
            Add(en, "字色", "Text color");
            Add(en, "插入表格", "Insert table");
            Add(en, "插入行", "Insert row");
            Add(en, "插入列", "Insert column");
            Add(en, "删除行", "Delete row");
            Add(en, "删除列", "Delete column");
            Add(en, "另存为", "Save as");
            Add(en, "放大", "Zoom in");
            Add(en, "缩小", "Zoom out");
            Add(en, "适配", "Fit");
            Add(en, "填充", "Fill");
            Add(en, "左", "Left");
            Add(en, "中", "Center");
            Add(en, "右", "Right");
            Add(en, "求和", "Sum");
            Add(en, "平均", "Average");
            Add(en, "拆分", "Split");
            Add(en, "合并单元格", "Merge cells");
            Add(en, "拆分单元格", "Split cells");
            Add(en, "冻结窗格", "Freeze panes");
            Add(en, "取消冻结", "Unfreeze");
            Add(en, "列求和", "Column sum");
            Add(en, "列平均", "Column average");
            Add(en, "文本框", "Text box");
            Add(en, "矩形", "Rectangle");
            Add(en, "椭圆", "Ellipse");
            Add(en, "直线", "Line");
            Add(en, "图片", "Image");
            Add(en, "新建页", "New slide");
            Add(en, "复制页", "Duplicate slide");
            Add(en, "删除页", "Delete slide");
            Add(en, "背景", "Background");
            Add(en, "置顶", "Bring to front");
            Add(en, "置底", "Send to back");
            Add(en, "删除对象", "Delete object");
            Add(en, "复制对象", "Duplicate object");
            Add(en, "从头放映", "Present from start");
            Add(en, "命令", "Commands");

            // M8：更完整的 Office 页签与命令
            Add(en, "页面", "Page");
            Add(en, "审阅", "Review");
            Add(en, "设计", "Design");
            Add(en, "输出", "Output");
            Add(en, "删除线", "Strikethrough");
            Add(en, "两端对齐", "Justify");
            Add(en, "打印", "Print");
            Add(en, "导出 PDF", "Export PDF");
            Add(en, "关闭", "Close");
            Add(en, "查找", "Find");
            Add(en, "替换", "Replace");
            Add(en, "字数统计", "Word count");
            Add(en, "全选", "Select all");
            Add(en, "复制", "Copy");
            Add(en, "剪切", "Cut");
            Add(en, "粘贴", "Paste");
            Add(en, "填充色", "Fill color");
            Add(en, "数字格式", "Number format");
            Add(en, "升序排序", "Sort ascending");
            Add(en, "降序排序", "Sort descending");
            Add(en, "新建工作表", "New sheet");
            Add(en, "重命名", "Rename");
            Add(en, "删除工作表", "Delete sheet");
            Add(en, "自适应列宽", "Auto-fit columns");
            Add(en, "版式", "Layout");
            Add(en, "对齐", "Align");
            Add(en, "背景样式", "Background style");
            Add(en, "切换", "Transition");
            Add(en, "演讲者备注", "Speaker notes");
            Add(en, "背景颜色", "Background color");
            Add(en, "对象填充", "Shape fill");
            Add(en, "对象边框", "Shape outline");
            Add(en, "文字颜色", "Text color");
            Add(en, "从当前页", "From current slide");
            Add(en, "再制对象", "Duplicate object");
            Add(en, "幻灯片", "Slides");
            Add(en, "页眉页脚", "Header & footer");
            Add(en, "批注", "Comments");
            Add(en, "数据验证", "Data validation");
            Add(en, "清除验证", "Clear validation");
            Add(en, "条件格式", "Conditional formatting");
            Add(en, "清除规则", "Clear rules");
            Add(en, "自定义表格", "Custom table");
            Add(en, "自动求和", "AutoSum");
            Add(en, "删除当前页", "Delete current slide");
            Add(en, "复制当前页", "Duplicate current slide");

            // ---- 主窗体 / 对话框 ----
            Add(en, "确定", "OK");
            Add(en, "是", "Yes");
            Add(en, "否", "No");
            Add(en, "重试", "Retry");
            Add(en, "忽略", "Ignore");
            Add(en, "中止", "Abort");
            Add(en, "未命名文档", "Untitled document");
            Add(en, "未命名表格", "Untitled spreadsheet");
            Add(en, "未命名演示", "Untitled presentation");
            Add(en, "打开文档", "Open document");
            Add(en, "另存为", "Save as");
            Add(en, "保存模板", "Save template");
            Add(en, "插入图片", "Insert image");
            Add(en, "所有文件", "All files");
            Add(en, "Word 文档", "Word document");
            Add(en, "Excel 工作簿", "Excel workbook");
            Add(en, "PowerPoint 演示文稿", "PowerPoint presentation");
            Add(en, "CSV 文本", "CSV text");
            Add(en, "图片文件", "Image files");
            Add(en, "NOVA 文字文档", "NOVA document");
            Add(en, "NOVA 电子表格", "NOVA spreadsheet");
            Add(en, "NOVA 演示文稿", "NOVA presentation");
            Add(en, "NOVA 与 Office 文档", "NOVA and Office documents");
            Add(en, "另存为你的文件", "Save a copy as your file");
            Add(en, "保存失败：", "Save failed: ");
            Add(en, "无法打开文件：", "Could not open the file: ");
            Add(en, "文件不存在：", "File not found: ");
            Add(en, "暂不支持该文件类型：", "Unsupported file type: ");
            Add(en, "支持：", "Supported: ");
            Add(en, "旧版格式", "Legacy format");
            Add(en, "文件格式无法解析：", "Could not parse the file: ");
            Add(en, "已用内置解析器导入 ", "Imported with the built-in parser ");
            Add(en, "（内容级） · 保存请另存为 ", " (content-level). Save as ");
            Add(en, "模板已作为新文档打开 · Ctrl+S 另存为你的文件 · 原始模板缓存未被修改",
                "Template opened as a new document · Ctrl+S to save your copy · the template cache was not modified");
            Add(en, "AI 生成内容", "AI generated content");
            Add(en, "AI 已生成 ", "AI generated ");
            Add(en, " · 尚未保存，Ctrl+S 可另存", " · not saved yet; Ctrl+S to save a copy");
            Add(en, "AI 内容打开失败：", "Could not open AI output: ");
            Add(en, "文件格式无法解析", "Could not parse the file");
            Add(en, "有未保存的修改。", "has unsaved changes.");
            Add(en, "是否保存？", "Save now?");
            Add(en, "已从桌面右键菜单移除。可随时在此重新启用。",
                "Removed from the Explorer “New” menu. You can re-enable it here at any time.");
            Add(en, "已注册桌面右键「新建」：文字文档 / 电子表格 / 演示文稿。\n如资源管理器未刷新，注销或重启后可立即看到。",
                "Registered Explorer “New”: Document / Spreadsheet / Presentation.\nIf Explorer has not refreshed, sign out or restart to see it.");
            Add(en, "注册失败：", "Registration failed: ");
            Add(en, "已在以下目录重建三种空白模板：\n", "Rebuilt the three blank templates in:\n");
            Add(en, "生成模板失败：", "Could not create templates: ");
            Add(en, "无法插入图片：", "Could not insert the image: ");
            Add(en, "GDI+ DESKTOP SUITE", "GDI+ DESKTOP SUITE");

            // ---- 命令面板 ----
            Add(en, "NOVA 命令面板", "NOVA Command Palette");
            Add(en, "搜索命令，例如：保存 / 表格 / 缩放 / 模板", "Search commands, e.g. save / table / zoom / template");
            Add(en, "没有匹配的命令", "No matching commands");
            Add(en, "试试更短的关键词，或直接按 Esc 返回编辑器。", "Try a shorter keyword, or press Esc to return.");
            Add(en, "↑↓ 选择    Enter 执行    Esc 关闭", "↑↓ select    Enter run    Esc close");
            Add(en, "滚轮或 ↑↓ 查看更多", "wheel or ↑↓ to scroll");
            Add(en, "关闭当前标签", "Close tab");
            Add(en, "放大文档", "Zoom document in");
            Add(en, "缩小文档", "Zoom document out");
            Add(en, "文档适配窗口", "Fit document to window");
            Add(en, "AI 创作工作台", "AI Studio");
            Add(en, "模板资源库", "Template library");
            Add(en, "快捷命令面板", "Command palette");
            Add(en, "界面放大 10%", "UI scale +10%");
            Add(en, "界面缩小 10%", "UI scale −10%");
            Add(en, "字号增大", "Increase font size");
            Add(en, "字号减小", "Decrease font size");
            Add(en, "段落居中", "Center paragraph");
            Add(en, "插入 3×3 表格", "Insert 3×3 table");
            Add(en, "表格插入行", "Insert table row");
            Add(en, "表格插入列", "Insert table column");
            Add(en, "对选中区域求和", "Sum selected cells");
            Add(en, "对选中区域求平均", "Average selected cells");
            Add(en, "循环切换填充色", "Cycle fill color");
            Add(en, "插入文本框", "Insert text box");
            Add(en, "新建幻灯片", "New slide");
            Add(en, "复制当前页", "Duplicate current slide");
            Add(en, "删除当前页", "Delete current slide");
            Add(en, "对象置顶", "Bring object to front");
            Add(en, "对象置底", "Send object to back");
            Add(en, "删除选中对象", "Delete selected object");
            Add(en, "编辑", "Edit");
            Add(en, "界面缩放", "Interface scale");
            Add(en, "文字", "Text");
            Add(en, "帮助", "Help");

            // ---- 模板库 ----
            Add(en, "NOVA 模板资源库", "NOVA Template Library");
            Add(en, "搜索模板名称、场景、标签…", "Search template name, use case, tag…");
            Add(en, "模板资源库", "Template library");
            Add(en, "全球免费模板 · 在线预览 · 直接下载 · 可编辑", "Free templates worldwide · preview · download · editable");
            Add(en, "双击卡片预览并打开 · 滚轮翻页 · Esc 关闭", "Double-click to preview/open · wheel to page · Esc to close");
            Add(en, "来源与类型", "Source & type");
            Add(en, "全部模板", "All templates");
            Add(en, "国内站点", "Domestic sites");
            Add(en, "许可提示", "License notice");
            Add(en, "模板只存元数据与下载入口，不在安装包内预打包。每个模板都会显示来源、许可与署名要求。",
                "Only metadata and download links are stored; templates are not bundled. Every item shows its source, license and attribution.");
            Add(en, "在线源：", "Online source: ");
            Add(en, "连接中…", "connecting…");
            Add(en, "已连接", "connected");
            Add(en, "离线缓存", "offline cache");
            Add(en, "刷新", "Refresh");
            Add(en, "没有匹配的模板", "No matching templates");
            Add(en, "换个关键词，或点左侧「国内站点」浏览更多来源。",
                "Try another keyword, or open “Domestic sites” on the left.");
            Add(en, "正在加载在线模板索引…", "Loading the online template index…");
            Add(en, "首次会缓存到本机，之后秒开。内置 DOCX / XLSX 已可立即使用。",
                "It is cached on first load. Built-in DOCX / XLSX templates are ready now.");
            Add(en, "国内与海外源站", "Domestic & overseas sources");
            Add(en, "这些站点提供免费模板，但下载可能需登录、附件为 RAR 或走站点页面。点「打开源站」用浏览器直达。",
                "These sites offer free templates, but downloads may require login, use RAR, or go through their pages. Open the source in your browser.");
            Add(en, "打开源站 ↗", "Open source ↗");
            Add(en, "源站直达", "Open the source site");
            Add(en, "国内站点多使用压缩包或登录下载，NOVA 不绕过站点限制，直接打开源站更稳妥。",
                "Domestic sites often use archives or login-gated downloads. NOVA does not bypass site restrictions; opening the source is more reliable.");
            Add(en, "选择左侧模板查看详情", "Select a template to see details");
            Add(en, "来源：", "Source: ");
            Add(en, "许可：", "License: ");
            Add(en, "页面预览", "Page preview");
            Add(en, "预览并打开", "Preview & open");
            Add(en, "正在下载…", "Downloading…");
            Add(en, "下载文件", "Download file");
            Add(en, "查看来源页 ↗", "View source ↗");
            Add(en, "暂无封面 · 下载后可在 NOVA 中预览", "No cover · preview in NOVA after download");
            Add(en, "封面加载中…", "Loading cover…");
            Add(en, "共 ", "Total ");
            Add(en, " 套", " templates");
            Add(en, "正在准备模板目录…", "Preparing the template catalog…");
            Add(en, "正在连接在线模板索引（首次约 1 MB）…", "Connecting to the online template index (about 1 MB on first run)…");
            Add(en, "在线 ", "Online ");
            Add(en, " 套 PPTX · 内置 ", " PPTX · built-in ");
            Add(en, " 套 DOCX/XLSX", " DOCX/XLSX");
            Add(en, "在线模板暂不可用，仍可使用内置模板。", "Online templates are unavailable; built-in templates still work.");
            Add(en, "无法打开浏览器：", "Could not open the browser: ");
            Add(en, "正在下载「", "Downloading “");
            Add(en, "下载内容为空或过小", "Downloaded content is empty or too small");
            Add(en, "返回内容不是有效的 Office ZIP 文件（可能被源站拦截）",
                "The response is not a valid Office ZIP file (it may be blocked by the source site)");
            Add(en, "已下载 ", "Downloaded ");
            Add(en, "下载失败：", "Download failed: ");
            Add(en, "已保存：", "Saved: ");
            Add(en, "（同目录已生成来源与许可说明）", " (source and license notes were written alongside)");
            Add(en, "来源与许可说明", "Source and license notes");
            Add(en, "正在加载在线模板索引…", "Loading the online template index…");

            // ---- 关于页 ----
            Add(en, "关于", "About");
            Add(en, "版本", "Version");
            Add(en, "开源许可", "Open-source license");
            Add(en, "技术细节", "Technical details");
            Add(en, "第三方组件", "Third-party notices");
            Add(en, "界面语言", "Interface language");
            Add(en, "切换后立即生效，无需重启。", "Changes apply immediately; no restart required.");
            Add(en, "产品", "Product");
            Add(en, "运行时", "Runtime");
            Add(en, "界面", "UI");
            Add(en, "文档格式", "Document formats");
            Add(en, "代码许可证", "Code license");
            Add(en, "仓库", "Repository");
            Add(en, "构建", "Build");
            Add(en, "维护者", "Maintainer");
            Add(en, "复制的许可文本已放入剪贴板。", "The license text was copied to the clipboard.");
            Add(en, "复制 MIT 许可", "Copy MIT license");
            Add(en, "打开 LICENSE", "Open LICENSE");
            Add(en, "打开 GitHub", "Open GitHub");
            Add(en, "关闭", "Close");
            Add(en, "未找到 LICENSE 文件。", "LICENSE file not found.");
            Add(en, "GitHub 仓库尚未发布。发布前请在 AppInfo.cs 里替换仓库地址。",
                "The GitHub repository is not published yet. Replace the URL in AppInfo.cs before release.");
            Add(en, "源码以 MIT 许可证发布；模板和第三方资源不适用 MIT。",
                "MIT covers the code only; templates and third-party assets keep their own licenses.");
            Add(en, "许可全文", "Full license text");
            Add(en, "商业使用", "Commercial use");
            Add(en, "修改与再发布", "Modify and redistribute");
            Add(en, "保留版权与许可声明", "Keep the copyright and license notice");
            Add(en, "无担保", "No warranty");
            Add(en, "本软件按“原样”提供，不附带任何明示或暗示担保。", "The software is provided “as is”, without any express or implied warranty.");
            Add(en, "纯 C# / .NET Framework 4.8 / Windows Forms。界面 GDI+ 自绘，不依赖第三方 UI 库。",
                "C# / .NET Framework 4.8 / Windows Forms. The UI is custom GDI+; no third-party UI library.");
            Add(en, "不使用 Office、WPS 或 COM：DOCX / XLSX / PPTX 由内置读写器处理。",
                "No Office, WPS or COM: DOCX / XLSX / PPTX are handled by built-in readers and writers.");
            Add(en, "文本输入使用原生 TextBox 作为输入法与剪贴板桥接。",
                "Native TextBox is used only as the IME and clipboard bridge.");
            Add(en, "GitHub 发布前请替换仓库地址，并确认 dist 不包含私人 Key 或缓存。",
                "Before publishing to GitHub, replace the repository URL and ensure dist contains no private keys or caches.");
            Add(en, "无第三方 UI 库", "No third-party UI library");
            Add(en, "原生 TextBox 输入桥接", "Native TextBox input bridge");
            Add(en, "90%–150% 界面缩放", "90%–150% UI scaling");
            Add(en, "内置 OOXML 读写器", "Built-in OOXML reader/writer");
            Add(en, "csc.exe 验证探针", "csc.exe verification probes");
            Add(en, "NuGet 依赖: 0", "NuGet dependencies: 0");

            // ---- 动态文案 / 文件过滤器 / 命令补充 ----
            Add(en, "「{0}」有未保存的修改。\n\n是否保存？", "“{0}” has unsaved changes.\n\nSave now?");
            Add(en, " 条 · ", " results · ");
            Add(en, " 页", " pages");
            Add(en, "新建文档", "New document");
            Add(en, "打开文件", "Open file");
            Add(en, "关于与语言", "About & language");
            Add(en, "插入 3×3 表格", "Insert 3×3 table");
            Add(en, "循环切换填充色", "Cycle fill color");
            Add(en, "对选中区域求和", "Sum selected cells");
            Add(en, "对选中区域求平均", "Average selected cells");
            Add(en, "NOVA 电子表格 (*.nvxls)|*.nvxls|Excel 工作簿 (*.xlsx)|*.xlsx|CSV 文本 (*.csv)|*.csv",
                "NOVA spreadsheet (*.nvxls)|*.nvxls|Excel workbook (*.xlsx)|*.xlsx|CSV text (*.csv)|*.csv");
            Add(en, "NOVA 演示文稿 (*.nvppt)|*.nvppt|PowerPoint 演示文稿 (*.pptx)|*.pptx",
                "NOVA presentation (*.nvppt)|*.nvppt|PowerPoint presentation (*.pptx)|*.pptx");
            Add(en, "NOVA 文字文档 (*.nvdoc)|*.nvdoc|Word 文档 (*.docx)|*.docx",
                "NOVA document (*.nvdoc)|*.nvdoc|Word document (*.docx)|*.docx");
            Add(en, "NOVA 与 Office 文档 (*.nvdoc;*.nvxls;*.nvppt;*.docx;*.xlsx;*.pptx)|*.nvdoc;*.nvxls;*.nvppt;*.docx;*.xlsx;*.pptx",
                "NOVA and Office documents (*.nvdoc;*.nvxls;*.nvppt;*.docx;*.xlsx;*.pptx)|*.nvdoc;*.nvxls;*.nvppt;*.docx;*.xlsx;*.pptx");
            Add(en, "Word 文档 (*.docx;*.doc;*.rtf)|*.docx;*.doc;*.rtf", "Word documents (*.docx;*.doc;*.rtf)|*.docx;*.doc;*.rtf");
            Add(en, "Excel 工作簿 (*.xlsx;*.xls;*.csv;*.tsv)|*.xlsx;*.xls;*.csv;*.tsv", "Excel workbooks (*.xlsx;*.xls;*.csv;*.tsv)|*.xlsx;*.xls;*.csv;*.tsv");
            Add(en, "PowerPoint 演示 (*.pptx;*.ppt)|*.pptx;*.ppt", "PowerPoint presentations (*.pptx;*.ppt)|*.pptx;*.ppt");
            Add(en, "所有文件 (*.*)|*.*", "All files (*.*)|*.*");
            Add(en, "图片文件 (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp", "Image files (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp");
            Add(en, "Word 文档 (*.docx)|*.docx", "Word document (*.docx)|*.docx");
            Add(en, "Excel 工作簿 (*.xlsx)|*.xlsx", "Excel workbook (*.xlsx)|*.xlsx");
            Add(en, "PowerPoint 演示文稿 (*.pptx)|*.pptx", "PowerPoint presentation (*.pptx)|*.pptx");
            Add(en, "第一PPT：免费、更新快，附件多为 RAR", "1PPT: free, frequently updated, often RAR attachments");
            Add(en, "51PPT：免费 PPTX，页面直接下载", "51PPT: free PPTX, direct page downloads");
            Add(en, "OfficePLUS：中文商务模板，免费/会员并存", "OfficePLUS: Chinese business templates, free and members-only");
            Add(en, "PresentationGO：国际版式，需署名", "PresentationGO: international layouts, attribution required");
            Add(en, "更多", "More");

            // ---- AI 工作台 ----
            Add(en, "NOVA AI 创作", "NOVA AI Studio");
            Add(en, "就绪：填写需求后点击「生成并打开」。", "Ready: describe what you need, then click “Generate & open”.");
            Add(en, "输入需求 · 直接生成 · 可继续编辑", "Describe · generate · keep editing");
            Add(en, "生成什么", "What to create");
            Add(en, "需求描述", "Your brief");
            Add(en, "写清楚主题、受众、页数/行数与风格，模型会直接产出可编辑文件。",
                "Describe the topic, audience, page/row count and style; the model writes an editable file.");
            Add(en, "Ctrl + Enter 生成    ·    支持粘贴长需求 / 从其他文档复制",
                "Ctrl + Enter to generate    ·    paste long briefs / copy from other documents");
            Add(en, " 字", " chars");
            Add(en, "模型连接", "Model connection");
            Add(en, "本地模型", "Local model");
            Add(en, "云端 API", "Cloud API");
            Add(en, "API 端点", "API endpoint");
            Add(en, "模型名称", "Model name");
            Add(en, "API Key（本地模型可留空）", "API Key (optional for local models)");
            Add(en, "隐藏", "Hide");
            Add(en, "显示", "Show");
            Add(en, "本地端点无需 Key；Ollama 默认 11434，LM Studio 默认 1234。",
                "Local endpoints need no key; Ollama defaults to 11434, LM Studio to 1234.");
            Add(en, "Key 仅保存在本机，并用 Windows DPAPI 加密。",
                "The key is stored only on this PC, encrypted with Windows DPAPI.");
            Add(en, "正在连接…", "Connecting…");
            Add(en, "测试连接", "Test connection");
            Add(en, "生成结果会作为未保存的新文档打开，可直接编辑并另存为 Office 文件。",
                "The result opens as an unsaved new document; edit it and save as an Office file.");
            Add(en, "取消", "Cancel");
            Add(en, "生成中…", "Generating…");
            Add(en, "生成并打开", "Generate & open");
            Add(en, "请先写清楚生成需求（至少 4 个字）。", "Please describe what to generate (at least 4 characters).");
            Add(en, "正在准备请求…", "Preparing the request…");
            Add(en, "正在测试连接…", "Testing the connection…");
            Add(en, "连接成功 · ", "Connected · ");
            Add(en, "连接失败：", "Connection failed: ");
            Add(en, "Ollama 本地", "Ollama local");
            Add(en, "智谱 GLM", "Zhipu GLM");
            Add(en, "自定义", "Custom");

            // ---- 状态栏 / 编辑器状态 ----
            Add(en, "第 {0} / {1} 页   ·   表格 {2}×{3}   第 {4} 行第 {5} 列",
                "Page {0} / {1}   ·   Table {2}×{3}   ·   row {4}, column {5}");
            Add(en, "第 {0} / {1} 页   ·   {2} 字", "Page {0} / {1}   ·   {2} words");
            Add(en, "   ·   {0} 个表格", "   ·   tables: {0}");
            Add(en, "第 {0} / {1} 页   ·   16:9   ·   {2} 个对象   ·   {3}",
                "Slide {0} / {1}   ·   16:9   ·   objects: {2}   ·   {3}");
            Add(en, "已选中对象", "Object selected");
            Add(en, "未选中", "No selection");
            Add(en, "   ·   选区 {0}×{1}", "   ·   Selection {0}×{1}");
            Add(en, "   ·   数值 {0}   求和 {1}   平均 {2}", "   ·   Count {0}   Sum {1}   Avg {2}");
            Add(en, "   ·   缩放 {0}%", "   ·   Zoom {0}%");

            LangPacks.Register();
        }

        /// <summary>注册内置语言包；数据在 LangPacks.cs，缺词自动回退英文。</summary>
        internal static void RegisterPack(string code, string name, string native, string text)
        {
            if (Exists(code)) return;
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (string raw in text.Split('\n'))
            {
                string line = raw.TrimEnd('\r');
                if (line.Length == 0 || line[0] == '#' || line[0] == ';') continue;
                int eq = line.IndexOf('=');
                if (eq <= 0) continue;
                string key = line.Substring(0, eq);
                string val = line.Substring(eq + 1);
                if (key.Length > 0 && val.Length > 0) map[key] = val;
            }
            Packs[code] = map;
            Languages.Add(new LanguageInfo(code, name, native));
        }

        private static void Add(Dictionary<string, string> pack, string zh, string en)
        {
            pack[zh] = en;
        }

        private static void LoadExternalPacks()
        {
            try
            {
                var dirs = new List<string>();
                string app = Path.Combine(ApplicationStartupPath(), "lang");
                if (Directory.Exists(app)) dirs.Add(app);
                string user = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice", "lang");
                if (Directory.Exists(user)) dirs.Add(user);
                if (dirs.Count == 0) return;

                foreach (string dir in dirs)
                {
                    foreach (string file in Directory.GetFiles(dir, "*.lng"))
                    {
                        try
                        {
                            var lines = File.ReadAllLines(file, Encoding.UTF8);
                            string code = null, name = null, native = null;
                            var map = new Dictionary<string, string>(StringComparer.Ordinal);
                            foreach (string raw in lines)
                            {
                                string line = raw.Trim();
                                if (line.Length == 0 || line.StartsWith("#") || line.StartsWith(";")) continue;
                                int eq = line.IndexOf('=');
                                if (eq <= 0) continue;
                                string key = line.Substring(0, eq).Trim();
                                string val = line.Substring(eq + 1).Trim();
                                if (key.Equals("code", StringComparison.OrdinalIgnoreCase)) code = val;
                                else if (key.Equals("name", StringComparison.OrdinalIgnoreCase)) name = val;
                                else if (key.Equals("native", StringComparison.OrdinalIgnoreCase)) native = val;
                                else if (key.Length > 0 && val.Length > 0) map[key] = val;
                            }
                            if (string.IsNullOrEmpty(code) || Exists(code)) continue;
                            if (string.IsNullOrEmpty(name)) name = code;
                            if (string.IsNullOrEmpty(native)) native = name;
                            Packs[code] = map;
                            Languages.Add(new LanguageInfo(code, name, native));
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        private static string ApplicationStartupPath()
        {
            try { return System.Windows.Forms.Application.StartupPath; }
            catch { return AppDomain.CurrentDomain.BaseDirectory; }
        }

        // ---- 繁體：常用詞優先替換，再做字對字轉換；只用於界面，不碰文檔 ----
        private static readonly Dictionary<string, string> TwPhrases = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            {"打开","開啟"},{"保存","儲存"},{"另存为","另存為"},{"设置","設定"},{"文件","檔案"},
            {"在线","線上"},{"网络","網路"},{"信息","資訊"},{"支持","支援"},{"用户","使用者"},
            {"界面","介面"},{"加载","載入"},{"打印","列印"},{"视频","影片"},{"软件","軟體"},
            {"默认","預設"},{"鼠标","滑鼠"},{"双击","雙擊"},{"单击","點擊"},{"复制","複製"},
            {"粘贴","貼上"},{"剪贴板","剪貼簿"},{"撤销","復原"},{"搜索","搜尋"},{"查找","尋找"},
            {"链接","連結"},{"许可证","授權條款"},{"开源","開源"},{"代码","程式碼"},{"构建","建置"},
            {"运行","執行"},{"环境","環境"},{"依赖","相依"},{"组件","元件"},{"仓库","儲存庫"},
            {"项目","專案"},{"发布","發佈"},{"下载","下載"},{"上传","上傳"},{"预览","預覽"},
            {"模板","範本"},{"幻灯片","投影片"},{"演示文稿","簡報"},{"电子表格","試算表"},
            {"文字文档","文字文件"},{"文档","文件"},{"图片","圖片"},{"字体","字型"},{"字号","字級"},
            {"加粗","粗體"},{"斜体","斜體"},{"下划线","底線"},{"对齐","對齊"},{"项目符号","項目符號"},
            {"合并","合併"},{"拆分","拆分"},{"冻结","凍結"},{"闭窗格","閉窗格"},{"求和","加總"},
            {"平均","平均值"},{"填充","填滿"},{"椭圆","橢圓"},{"直线","直線"},{"置顶","最上層"},
            {"置底","最下層"},{"页面","頁面"},{"页码","頁碼"},{"说明","說明"},{"帮助","說明"},
            {"关于","關於"},{"语言","語言"},{"切换","切換"},{"生效","生效"},{"重启","重新啟動"},
            {"许可","授權"},{"商业","商業"},{"私人","私人"},{"署名","標示作者"},{"转售","轉售"},
            {"来源","來源"},{"国内","國內"},{"海外","海外"},{"站点","網站"},{"网页","網頁"},
            {"登录","登入"},{"验证","驗證"},{"付费","付費"},{"免费","免費"},{"压缩包","壓縮檔"},
            {"云端","雲端"},{"本地模型","本機模型"},{"工具","工具"},{"快捷","快捷"},{"界面缩放","介面縮放"},
            {"启动","啟動"},{"退出","結束"},{"更新","更新"},{"检查","檢查"},{"新建","新增"},
            {"打开本地文件","開啟本機檔案"},{"最近使用","最近使用"},{"在线预览","線上預覽"},
            {"直接下载","直接下載"},{"可编辑","可編輯"},{"元数据","中繼資料"},{"安装包","安裝包"},
            {"许可提示","授權提示"},{"连接中","連線中"},{"已连接","已連線"},{"离线缓存","離線快取"},
            {"正在加载","正在載入"},{"刷新","重新整理"},{"没有匹配","沒有符合"},{"滚轮翻页","滾輪翻頁"},
            {"搜索模板","搜尋範本"},{"来源与类型","來源與類型"},{"全部模板","全部範本"},
            {"国内站点","國內網站"},{"正在准备","正在準備"},{"正在连接","正在連線"},
            {"在线模板索引","線上範本索引"},{"内置","內建"},{"暂不可用","暫時無法使用"},
            {"正在下载","正在下載"},{"下载失败","下載失敗"},{"保存模板","儲存範本"},{"已保存","已儲存"},
            {"无法打开浏览器","無法開啟瀏覽器"},{"下载内容为空或过小","下載內容為空或過小"},
            {"返回内容不是有效的","傳回內容不是有效的"},{"关于页","關於頁"},{"版本","版本"},
            {"开源许可","開源授權"},{"技术细节","技術細節"},{"第三方组件","第三方元件"},
            {"界面语言","介面語言"},{"产品","產品"},{"运行时","執行環境"},{"文档格式","文件格式"},
            {"代码许可证","程式碼授權"},{"维护者","維護者"},{"许可全文","授權全文"},
            {"商业使用","商業使用"},{"修改与再发布","修改與再發佈"},{"无担保","無擔保"}
        };

        private static readonly List<KeyValuePair<string, string>> TwPhraseOrder = BuildTwOrder();

        private static List<KeyValuePair<string, string>> BuildTwOrder()
        {
            var list = new List<KeyValuePair<string, string>>();
            foreach (var kv in TwPhrases) list.Add(kv);
            list.Sort(delegate(KeyValuePair<string, string> a, KeyValuePair<string, string> b)
            {
                return b.Key.Length.CompareTo(a.Key.Length);
            });
            return list;
        }

        private static readonly Dictionary<char, char> TwChars = new Dictionary<char, char>
        {
            {'这','這'},{'个','個'},{'为','為'},{'与','與'},{'将','將'},{'对','對'},{'应','應'},
            {'开','開'},{'关','關'},{'设','設'},{'计','計'},{'划','劃'},{'动','動'},{'态','態'},
            {'员','員'},{'权','權'},{'档','檔'},{'电','電'},{'脑','腦'},{'视','視'},{'图','圖'},
            {'标','標'},{'签','簽'},{'书','書'},{'页','頁'},{'数','數'},{'据','據'},{'单','單'},
            {'并','並'},{'冻','凍'},{'结','結'},{'删','刪'},{'齐','齊'},{'号','號'},{'项','項'},
            {'历','歷'},{'适','適'},{'复','復'},{'当','當'},{'仅','僅'},{'体','體'},{'变','變'},
            {'换','換'},{'语','語'},{'种','種'},{'简','簡'},{'软','軟'},{'详','詳'},{'许','許'},
            {'协','協'},{'议','議'},{'发','發'},{'仓','倉'},{'库','庫'},{'托','託'},{'载','載'},
            {'预','預'},{'览','覽'},{'资','資'},{'连','連'},{'线','線'},{'内','內'},{'装','裝'},
            {'网','網'},{'络','絡'},{'显','顯'},{'选','選'},{'择','擇'},{'后','後'},{'频','頻'},
            {'镜','鏡'},{'头','頭'},{'颜','顏'},{'边','邊'},{'编','編'},{'销','銷'},
            {'货','貨'},{'币','幣'},{'额','額'},{'订','訂'},{'场','場'},{'备','備'},{'讲','講'},
            {'灯','燈'},{'圆','圓'},{'贴','貼'},{'缩','縮'},{'环','環'},{'赖','賴'},{'组','組'},
            {'业','業'},{'录','錄'},{'验','驗'},{'证','證'},{'支','支'},{'费','費'},{'国','國'},
            {'韩','韓'},{'专','專'},{'门','門'},{'职','職'},{'责','責'},{'诚','誠'},{'赞','讚'},
            {'输','輸'},{'积','積'},{'极','極'},{'热','熱'},{'无','無'},{'虚','虛'},
            {'云','雲'},{'带','帶'},{'师','師'},{'团','團'},{'队','隊'},{'气','氣'},
            {'质','質'},{'问','問'},{'题','題'},{'见','見'},{'觉','覺'},{'认','認'},{'识','識'},
            {'该','該'},{'说','說'},{'读','讀'},{'写','寫'},{'听','聽'},{'译','譯'},
            {'机','機'},{'构','構'},{'限','限'},{'规','規'},{'则','則'},
            {'准','準'},{'确','確'},{'实','實'},{'际','際'},{'现','現'},{'总','總'},
            {'统','統'},{'量','量'},{'测','測'},{'试','試'}
        };

        private static string ToTraditional(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            string t = s;
            foreach (var kv in TwPhraseOrder)
            {
                if (t.IndexOf(kv.Key, StringComparison.Ordinal) >= 0)
                    t = t.Replace(kv.Key, kv.Value);
            }
            var sb = new StringBuilder(t.Length);
            foreach (char c in t)
            {
                char v;
                sb.Append(TwChars.TryGetValue(c, out v) ? v : c);
            }
            return sb.ToString();
        }
    }
}

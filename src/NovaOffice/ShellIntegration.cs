using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

namespace NovaOffice
{
    /// <summary>桌面右键「新建」与文件关联（仅写 HKCU，可随时撤销）。</summary>
    public static class ShellIntegration
    {
        private const string ClassesRoot = @"Software\Classes";
        private const string DocExt = ".nvdoc";
        private const string SheetExt = ".nvxls";
        private const string SlideExt = ".nvppt";
        private const string DocProg = "NovaOffice.Document";
        private const string SheetProg = "NovaOffice.Sheet";
        private const string SlideProg = "NovaOffice.Slide";

        public static string AppDir
        {
            get { return Path.GetDirectoryName(Application.ExecutablePath); }
        }

        public static string TemplatesDir
        {
            get { return Path.Combine(AppDir, "Templates"); }
        }

        public static string ExePath
        {
            get { return Application.ExecutablePath; }
        }

        private static string SettingsPath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice");
                try { Directory.CreateDirectory(dir); } catch { }
                return Path.Combine(dir, "settings.ini");
            }
        }

        /// <summary>是否在启动时自动恢复右键注册（用户可在设置中关闭）。</summary>
        public static bool AutoRegister
        {
            get
            {
                try
                {
                    if (!File.Exists(SettingsPath)) return true;
                    foreach (var line in File.ReadAllLines(SettingsPath))
                        if (line.Trim() == "shell=0") return false;
                    return true;
                }
                catch { return true; }
            }
            set
            {
                try { File.WriteAllText(SettingsPath, "shell=" + (value ? "1" : "0") + Environment.NewLine); } catch { }
            }
        }

        public static string DocTemplate { get { return Path.Combine(TemplatesDir, "空白文字.nvdoc"); } }
        public static string SheetTemplate { get { return Path.Combine(TemplatesDir, "空白表格.nvxls"); } }
        public static string SlideTemplate { get { return Path.Combine(TemplatesDir, "空白演示.nvppt"); } }

        public static EditorKind KindOf(string ext)
        {
            ext = (ext ?? "").ToLowerInvariant();
            if (ext == ".docx" || ext == ".doc" || ext == DocExt || ext == ".rtf") return EditorKind.Doc;
            if (ext == ".xlsx" || ext == ".xls" || ext == SheetExt || ext == ".csv" || ext == ".tsv") return EditorKind.Sheet;
            if (ext == ".pptx" || ext == ".ppt" || ext == SlideExt) return EditorKind.Slide;
            if (ext == ".eml") return EditorKind.Mail;
            if (ext == ".nvnb") return EditorKind.Notes;
            if (ext == ".nvdb") return EditorKind.Database;
            if (ext == ".nvpub") return EditorKind.Publisher;
            return EditorKind.None;
        }

        public static void EnsureTemplates(bool force = false)
        {
            Directory.CreateDirectory(TemplatesDir);
            if (force || !File.Exists(DocTemplate))
                DocxIO.Save(DocModel.CreateBlank(), DocTemplate);
            if (force || !File.Exists(SheetTemplate))
                XlsxIO.Save(Workbook.CreateEmpty(), SheetTemplate);
            if (force || !File.Exists(SlideTemplate))
                DeckIO.Save(Deck.CreateEmpty(), SlideTemplate);
        }

        public static bool IsEnabled()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(ClassesRoot + @"\" + DocExt + @"\ShellNew"))
                {
                    if (key == null) return false;
                    string file = key.GetValue("FileName") as string;
                    if (string.IsNullOrEmpty(file) || !File.Exists(file)) return false;
                }
                // 程序目录变化后需要重新注册，保证“新建”与“打开方式”指向当前 exe
                using (var cmd = Registry.CurrentUser.OpenSubKey(ClassesRoot + @"\Applications\NovaOffice.exe\shell\open\command"))
                {
                    string command = cmd == null ? null : cmd.GetValue("") as string;
                    return command != null && command.IndexOf(ExePath, StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            catch { return false; }
        }

        public static void Register()
        {
            EnsureTemplates();
            using (var classes = Registry.CurrentUser.CreateSubKey(ClassesRoot))
            {
                if (classes == null) return;
                RegisterOne(classes, DocExt, DocProg, "NOVA 文字文档", DocTemplate, "application/vnd.nova.document");
                RegisterOne(classes, SheetExt, SheetProg, "NOVA 电子表格", SheetTemplate, "application/vnd.nova.sheet");
                RegisterOne(classes, SlideExt, SlideProg, "NOVA 演示文稿", SlideTemplate, "application/vnd.nova.slide");

                // 打开方式候选（不改默认打开程序）
                AddOpenWith(classes, ".docx", DocProg);
                AddOpenWith(classes, ".xlsx", SheetProg);
                AddOpenWith(classes, ".pptx", SlideProg);
                AddOpenWith(classes, ".doc", DocProg);
                AddOpenWith(classes, ".xls", SheetProg);
                AddOpenWith(classes, ".ppt", SlideProg);
                AddOpenWith(classes, ".rtf", DocProg);
                AddOpenWith(classes, ".csv", SheetProg);
                AddOpenWith(classes, ".tsv", SheetProg);

                // 没有可用打开程序时（例如本机没有 Office/WPS），把双击默认交给 NovaOffice
                EnsureDefaultIfUnhandled(classes, ".docx", DocProg);
                EnsureDefaultIfUnhandled(classes, ".xlsx", SheetProg);
                EnsureDefaultIfUnhandled(classes, ".pptx", SlideProg);
                EnsureDefaultIfUnhandled(classes, ".doc", DocProg);
                EnsureDefaultIfUnhandled(classes, ".xls", SheetProg);
                EnsureDefaultIfUnhandled(classes, ".ppt", SlideProg);
                EnsureDefaultIfUnhandled(classes, ".csv", SheetProg);
                EnsureDefaultIfUnhandled(classes, ".tsv", SheetProg);

                foreach (string ext in new[] { ".docx", ".doc", ".rtf", ".xlsx", ".xls", ".csv", ".tsv", ".pptx", ".ppt" })
                    AddContextMenu(classes, ext);

                using (var app = classes.CreateSubKey(@"Applications\NovaOffice.exe"))
                {
                    if (app != null)
                    {
                        app.SetValue("FriendlyAppName", "NOVA OFFICE");
                        using (var st = app.CreateSubKey("SupportedTypes"))
                            if (st != null)
                                foreach (string ext in new[] { ".docx", ".doc", ".rtf", ".xlsx", ".xls", ".csv", ".tsv", ".pptx", ".ppt" })
                                    st.SetValue(ext, "");
                    }
                }
                using (var app = classes.CreateSubKey(@"Applications\NovaOffice.exe\shell\open\command"))
                    if (app != null) app.SetValue("", "\"" + ExePath + "\" \"%1\"");
            }
            RefreshShell();
        }

        private static void RegisterOne(RegistryKey classes, string ext, string progId, string friendly, string template, string contentType)
        {
            using (var e = classes.CreateSubKey(ext))
            {
                if (e == null) return;
                e.SetValue("", progId);
                e.SetValue("Content Type", contentType);
                e.SetValue("PerceivedType", "document");
                using (var sn = e.CreateSubKey("ShellNew"))
                {
                    if (sn != null)
                    {
                        sn.SetValue("FileName", template);
                        sn.SetValue("ItemName", friendly);
                    }
                }
                using (var owp = e.CreateSubKey("OpenWithProgids"))
                    if (owp != null) owp.SetValue(progId, new byte[0], RegistryValueKind.None);
            }

            using (var prog = classes.CreateSubKey(progId))
            {
                if (prog == null) return;
                prog.SetValue("", friendly);
                using (var icon = prog.CreateSubKey("DefaultIcon"))
                    if (icon != null) icon.SetValue("", "\"" + ExePath + "\",0");
                using (var cmd = prog.CreateSubKey(@"shell\open\command"))
                    if (cmd != null) cmd.SetValue("", "\"" + ExePath + "\" \"%1\"");
            }
        }

        private static void AddContextMenu(RegistryKey classes, string ext)
        {
            using (var menu = classes.CreateSubKey(ext + @"\shell\NovaOffice.Open"))
            {
                if (menu == null) return;
                menu.SetValue("MUIVerb", "用 NOVA OFFICE 打开");
                menu.SetValue("Icon", "\"" + ExePath + "\",0");
            }
            using (var cmd = classes.CreateSubKey(ext + @"\shell\NovaOffice.Open\command"))
                if (cmd != null) cmd.SetValue("", "\"" + ExePath + "\" \"%1\"");
        }

        private static void AddOpenWith(RegistryKey classes, string ext, string progId)
        {
            using (var e = classes.CreateSubKey(ext + @"\OpenWithProgids"))
                if (e != null) e.SetValue(progId, new byte[0], RegistryValueKind.None);
        }

        private static void EnsureDefaultIfUnhandled(RegistryKey classes, string ext, string progId)
        {
            if (HasUsableHandler(ext)) return;
            using (var e = classes.CreateSubKey(ext))
                if (e != null) e.SetValue("", progId);
        }

        private static bool HasUsableHandler(string ext)
        {
            try
            {
                var sb = new StringBuilder(1024);
                int len = sb.Capacity;
                int hr = AssocQueryString(0, 2, ext, null, sb, ref len);
                if (hr != 0 || len <= 1) return false;
                string path = sb.ToString();
                if (!File.Exists(path)) return false;
                string name = Path.GetFileName(path);
                if (string.Equals(name, "openwith.exe", StringComparison.OrdinalIgnoreCase)) return false;
                // 旧目录里的 NovaOffice 也算失效，便携复制后应改指当前 exe
                if (string.Equals(name, "NovaOffice.exe", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(path, ExePath, StringComparison.OrdinalIgnoreCase)) return false;
                return true;
            }
            catch { return false; }
        }

        private static void ClearDefaultIfOurs(RegistryKey classes, string ext, string progId)
        {
            try
            {
                using (var e = classes.OpenSubKey(ext, true))
                {
                    if (e == null) return;
                    string cur = e.GetValue("") as string;
                    if (string.Equals(cur, progId, StringComparison.OrdinalIgnoreCase))
                        e.DeleteValue("", false);
                }
            }
            catch { }
        }

        public static void Unregister()
        {
            try
            {
                using (var classes = Registry.CurrentUser.OpenSubKey(ClassesRoot, true))
                {
                    if (classes == null) return;
                    Delete(classes, DocExt);
                    Delete(classes, SheetExt);
                    Delete(classes, SlideExt);
                    Delete(classes, DocProg);
                    Delete(classes, SheetProg);
                    Delete(classes, SlideProg);
                    Delete(classes, @"Applications\NovaOffice.exe");
                    RemoveOpenWith(classes, ".docx", DocProg);
                    RemoveOpenWith(classes, ".xlsx", SheetProg);
                    RemoveOpenWith(classes, ".pptx", SlideProg);
                    RemoveOpenWith(classes, ".doc", DocProg);
                    RemoveOpenWith(classes, ".xls", SheetProg);
                    RemoveOpenWith(classes, ".ppt", SlideProg);
                    RemoveOpenWith(classes, ".rtf", DocProg);
                    RemoveOpenWith(classes, ".csv", SheetProg);
                    RemoveOpenWith(classes, ".tsv", SheetProg);
                    ClearDefaultIfOurs(classes, ".docx", DocProg);
                    ClearDefaultIfOurs(classes, ".xlsx", SheetProg);
                    ClearDefaultIfOurs(classes, ".pptx", SlideProg);
                    ClearDefaultIfOurs(classes, ".doc", DocProg);
                    ClearDefaultIfOurs(classes, ".xls", SheetProg);
                    ClearDefaultIfOurs(classes, ".ppt", SlideProg);
                    ClearDefaultIfOurs(classes, ".csv", SheetProg);
                    ClearDefaultIfOurs(classes, ".tsv", SheetProg);
                    foreach (string ext in new[] { ".docx", ".doc", ".rtf", ".xlsx", ".xls", ".csv", ".tsv", ".pptx", ".ppt" })
                        Delete(classes, ext + @"\shell\NovaOffice.Open");
                }
            }
            catch { }
            RefreshShell();
        }

        private static void Delete(RegistryKey classes, string name)
        {
            try { classes.DeleteSubKeyTree(name, false); } catch { }
        }

        private static void RemoveOpenWith(RegistryKey classes, string ext, string progId)
        {
            try
            {
                using (var k = classes.OpenSubKey(ext + @"\OpenWithProgids", true))
                {
                    if (k == null) return;
                    k.DeleteValue(progId, false);
                }
            }
            catch { }
        }

        [DllImport("shell32.dll")]
        private static extern void SHChangeNotify(int eventId, int flags, IntPtr item1, IntPtr item2);

        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
        private static extern int AssocQueryString(int flags, int str, string assoc, string extra, StringBuilder output, ref int len);

        public static void RefreshShell()
        {
            try { SHChangeNotify(0x08000000, 0x0000, IntPtr.Zero, IntPtr.Zero); } catch { }
        }
    }
}

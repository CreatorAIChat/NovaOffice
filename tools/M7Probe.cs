using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.UI;

namespace M7Probe
{
    internal static class Program
    {
        private static int _fail;
        private static readonly string Docs = @"E:\NovaOffice\docs";
        private static readonly string DocFile = @"E:\NovaOffice\tools\m3-table-test.docx";

        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try { Console.OutputEncoding = System.Text.Encoding.UTF8; } catch { }

            string original = Lang.Code;
            try
            {
                Report("LANG_COUNT", Lang.Available.Count == 10, "count=" + Lang.Available.Count);
                foreach (var info in Lang.Available) Console.WriteLine("LANG=" + info.Code + " " + info.Native);

                CheckLanguage("ru-RU", "Начать", "О программе", "Русский", "Segoe UI");
                CheckLanguage("ja-JP", "開始", "このアプリについて", "日本語", "Yu Gothic UI");
                CheckLanguage("ko-KR", "시작", "정보", "한국어", "Malgun Gothic");
                CheckLanguage("de-DE", "Start", "Info", "Deutsch", "Segoe UI");
                CheckLanguage("fr-FR", "Démarrer", "À propos", "Français", "Segoe UI");
                CheckLanguage("ar-SA", "ابدأ", "حول", "العربية", "Segoe UI");
                CheckLanguage("pt-BR", "Iniciar", "Sobre", "Português", "Segoe UI");

                Report("FALLBACK_EN", Lang.Set("ru-RU") && Lang.S("API 端点") == "API endpoint", Lang.S("API 端点"));
                Report("NO_RAW_CHINESE", Lang.Set("de-DE") && Lang.S("界面语言") == "Sprache", Lang.S("界面语言"));

                // 已打开文档后切换语言，状态栏必须跟着变。
                Lang.Set("en-US");
                var main = new MainForm();
                main.Size = new Size(1280, 800);
                main.Show();
                main.OpenFile(DocFile);
                Application.DoEvents();
                Lang.Set("ru-RU");
                Application.DoEvents();
                string status = StatusInfo(main);
                Report("STATUS_SWITCH_RU", status.Contains("Стр."), status);
                Snap(main, "screenshot-m7-ru-doc.png");
                main.Hide();
                main.Close();
                main.Dispose();

                foreach (var spec in new[]
                {
                    new[] { "ru-RU", "ru" },
                    new[] { "ja-JP", "ja" },
                    new[] { "ko-KR", "ko" },
                    new[] { "de-DE", "de" },
                    new[] { "fr-FR", "fr" },
                    new[] { "ar-SA", "ar" },
                    new[] { "pt-BR", "pt" }
                })
                {
                    Console.WriteLine("BEGIN=" + spec[0]);
                    Lang.Set(spec[0]);
                    var start = new MainForm();
                    start.Size = new Size(1280, 800);
                    start.Show();
                    Application.DoEvents();
                    Snap(start, "screenshot-m7-" + spec[1] + "-start.png");
                    start.OpenFile(DocFile);
                    Application.DoEvents();
                    Snap(start, "screenshot-m7-" + spec[1] + "-doc.png");
                    start.Hide();
                    start.Close();
                    start.Dispose();

                    var about = new AboutForm();
                    about.Show();
                    Application.DoEvents();
                    Report("ABOUT_" + spec[1], about.Text == Lang.S("关于") + " " + AppInfo.Product, about.Text);
                    Snap(about, "screenshot-m7-" + spec[1] + "-about.png");
                    if (spec[1] == "ru")
                    {
                        var tabField = typeof(AboutForm).GetField("_tab", BindingFlags.Instance | BindingFlags.NonPublic);
                        if (tabField != null) tabField.SetValue(about, "tech");
                        about.Invalidate();
                        Application.DoEvents();
                        Snap(about, "screenshot-m7-ru-tech.png");
                    }
                    about.Hide();
                    about.Dispose();
                }

                Report("VERSION", AppInfo.Version == "1.7.0", AppInfo.Version);
                string lic = AppInfo.LicensePath;
                Report("LICENSE_FILE", !string.IsNullOrEmpty(lic) && File.Exists(lic), lic ?? "(null)");
                Report("LICENSE_MIT", AppInfo.LicenseText.Contains("MIT License") && AppInfo.LicenseText.Contains("WITHOUT WARRANTY"), "MIT text");
            }
            finally
            {
                try { Lang.Set(original); } catch { }
            }

            Console.WriteLine("FAILCOUNT=" + _fail);
            Environment.ExitCode = _fail == 0 ? 0 : 1;
        }

        private static void CheckLanguage(string code, string start, string about, string native, string font)
        {
            if (!Lang.Set(code)) { Report("SET_" + code, false, "cannot set"); return; }
            Report("START_" + code, Lang.S("开始") == start, Lang.S("开始"));
            Report("ABOUT_" + code, Lang.S("关于") == about, Lang.S("关于"));
            Report("NATIVE_" + code, Lang.NativeName == native, Lang.NativeName);
            Report("FONT_" + code, Theme.UiFamily == font, Theme.UiFamily);
        }

        private static string StatusInfo(MainForm f)
        {
            try
            {
                var field = typeof(MainForm).GetField("_status", BindingFlags.Instance | BindingFlags.NonPublic);
                var view = field == null ? null : field.GetValue(f);
                var info = view == null ? null : view.GetType().GetField("Info", BindingFlags.Instance | BindingFlags.Public);
                return info == null ? "(no status)" : Convert.ToString(info.GetValue(view));
            }
            catch (Exception ex) { return "(error) " + ex.Message; }
        }

        private static void Snap(Form f, string name)
        {
            try
            {
                Directory.CreateDirectory(Docs);
                using (var bmp = new Bitmap(Math.Max(1, f.Width), Math.Max(1, f.Height)))
                {
                    f.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
                    bmp.Save(Path.Combine(Docs, name), ImageFormat.Png);
                }
                Console.WriteLine("SHOT=" + name + " " + f.Width + "x" + f.Height);
            }
            catch (Exception ex)
            {
                Report("SNAP_" + name, false, ex.Message);
            }
        }

        private static void Report(string name, bool ok, string detail)
        {
            if (!ok) _fail++;
            Console.WriteLine((ok ? "PASS " : "FAIL ") + name + "  " + detail);
        }
    }
}

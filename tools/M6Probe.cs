using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using NovaOffice;
using NovaOffice.Core;
using NovaOffice.UI;

namespace M6Probe
{
    internal static class Program
    {
        private static int _fail;
        private static string _docs = @"E:\NovaOffice\docs";

        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string original = Lang.Code;
            try
            {
                Report("LANG_COUNT", Lang.Available.Count >= 10, "count=" + Lang.Available.Count);
                Report("LANG_EN", Lang.Set("en-US") && Lang.S("开始") == "Start", Lang.S("开始"));
                Report("LANG_EN_ABOUT", Lang.S("关于") == "About", Lang.S("关于"));
                Report("LANG_EN_TEMPLATE", Lang.S("模板库") == "Templates", Lang.S("模板库"));

                var main = new MainForm();
                main.Size = new Size(1280, 800);
                main.Show();
                Application.DoEvents();
                Report("AUTO_APPLY_TITLE", main.Text.Contains("Start"), main.Text);
                Snap(main, "screenshot-m6-en-start.png");
                main.OpenFile(@"E:\NovaOffice\tools\m3-table-test.docx");
                Application.DoEvents();
                Report("AUTO_APPLY_RIBBON", main.Text.Contains("m3-table-test"), main.Text);
                Snap(main, "screenshot-m6-en-doc.png");
                main.Hide();

                var about = new AboutForm();
                about.Show();
                Application.DoEvents();
                Report("ABOUT_TITLE_EN", about.Text == "About " + AppInfo.Product, about.Text);
                Report("RIBBON_EN", new RibbonItem("x", "新建", "new", "文件").Label == "New", "ribbon label");
                Report("FORMAT_EN", Lang.S("文档格式") == "Document formats", Lang.S("文档格式"));
                Snap(about, "screenshot-m6-about-en.png");

                var tabField = typeof(AboutForm).GetField("_tab", BindingFlags.Instance | BindingFlags.NonPublic);
                var licenseField = typeof(AboutForm).GetField("_license", BindingFlags.Instance | BindingFlags.NonPublic);
                var layoutMethod = typeof(AboutForm).GetMethod("LayoutUI", BindingFlags.Instance | BindingFlags.NonPublic);
                if (tabField != null) tabField.SetValue(about, "license");
                if (licenseField != null) ((Control)licenseField.GetValue(about)).Visible = true;
                if (layoutMethod != null) layoutMethod.Invoke(about, null);
                about.Invalidate();
                Application.DoEvents();
                Snap(about, "screenshot-m6-about-license.png");
                about.Hide();
                about.Dispose();

                Report("LANG_TW", Lang.Set("zh-TW") && Lang.S("开始") == "開始", Lang.S("开始"));
                Report("LANG_TW_ABOUT", Lang.S("关于") == "關於", Lang.S("关于"));

                var aboutTw = new AboutForm();
                aboutTw.Show();
                Application.DoEvents();
                Report("ABOUT_TITLE_TW", aboutTw.Text == "關於 " + AppInfo.Product, aboutTw.Text);
                Snap(aboutTw, "screenshot-m6-about-tw.png");
                aboutTw.Hide();
                aboutTw.Dispose();

                Report("VERSION", AppInfo.Version == "1.7.0", AppInfo.Version);
                string lic = AppInfo.LicensePath;
                Report("LICENSE_FILE", !string.IsNullOrEmpty(lic) && File.Exists(lic), lic ?? "(null)");
                Report("LICENSE_MIT", AppInfo.LicenseText.Contains("MIT License") && AppInfo.LicenseText.Contains("WITHOUT WARRANTY"), "MIT text");

                main.Close();
            }
            finally
            {
                try { Lang.Set(original); } catch { }
            }

            Console.WriteLine("FAILCOUNT=" + _fail);
            Environment.ExitCode = _fail == 0 ? 0 : 1;
        }

        private static void Snap(Form f, string name)
        {
            try
            {
                Directory.CreateDirectory(_docs);
                using (var bmp = new Bitmap(Math.Max(1, f.Width), Math.Max(1, f.Height)))
                {
                    f.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
                    bmp.Save(Path.Combine(_docs, name), ImageFormat.Png);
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

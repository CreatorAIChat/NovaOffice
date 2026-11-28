using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice
{
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        private static void Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += (s, e) =>
            {
                MessageBox.Show("NOVA OFFICE 遇到异常：\n\n" + e.Exception.Message,
                    "NOVA OFFICE", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            if (args != null && args.Length > 0)
            {
                string a0 = args[0].Trim().ToLowerInvariant();
                if (a0 == "--register" || a0 == "/register")
                {
                    ShellIntegration.Register();
                    MessageBox.Show("已注册桌面右键“新建”菜单，并写入文件关联。", "NOVA OFFICE",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (a0 == "--register-silent" || a0 == "/register-silent")
                {
                    ShellIntegration.Register();
                    return;
                }
                if (a0 == "--unregister-silent" || a0 == "/unregister-silent")
                {
                    ShellIntegration.Unregister();
                    return;
                }
                if (a0 == "--unregister" || a0 == "/unregister")
                {
                    ShellIntegration.Unregister();
                    MessageBox.Show("已移除桌面右键“新建”菜单与文件关联（不会删除任何文档）。", "NOVA OFFICE",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }

            // 先初始化语言/字体，保证主窗体创建时的原生控件也使用当前语言的 UI 字体。
            string startupLanguage = Lang.Code;

            var form = new MainForm();
            if (args != null && args.Length > 0) form.InitialFile = args[0];
            Application.Run(form);
        }
    }
}

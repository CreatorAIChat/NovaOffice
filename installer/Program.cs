using System;
using System.IO;
using System.Windows.Forms;

namespace NovaOfficeSetup
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            if (HasSwitch(args, "verify"))
            {
                string output = GetValue(args, "out");
                if (string.IsNullOrEmpty(output))
                    output = Path.Combine(Path.GetTempPath(), "NovaOfficeSetup-verify.txt");
                string report = Installer.VerifyPayload(output);
                Console.WriteLine(report);
                return 0;
            }

            if (HasSwitch(args, "uninstall"))
            {
                bool silent = HasSwitch(args, "silent") || HasSwitch(args, "verysilent");
                string dir = GetValue(args, "dir");
                if (string.IsNullOrEmpty(dir)) dir = Installer.FindInstallDirectory();
                if (string.IsNullOrEmpty(dir))
                {
                    if (!silent) MessageBox.Show(SetupLang.P("notFound"), SetupLang.T("appTitle"),
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 2;
                }

                if (!silent)
                {
                    DialogResult r = MessageBox.Show(
                        SetupLang.P("confirm", dir),
                        SetupLang.T("appTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                    if (r != DialogResult.Yes) return 0;
                }

                try
                {
                    Installer.Uninstall(dir, silent, null);
                    if (!silent)
                        MessageBox.Show(SetupLang.P("uninstalled"), SetupLang.T("appTitle"),
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 0;
                }
                catch (Exception ex)
                {
                    WriteError(ex);
                    if (!silent) MessageBox.Show(SetupLang.P("uninstallFailed") + "\r\n\r\n" + ex.Message,
                        SetupLang.T("appTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return 1;
                }
            }

            if (HasSwitch(args, "silent") || HasSwitch(args, "verysilent"))
            {
                try
                {
                    var opt = new InstallOptions();
                    opt.Architecture = Installer.AutoArchitecture;
                    opt.Directory = GetValue(args, "dir");
                    if (string.IsNullOrEmpty(opt.Directory)) opt.Directory = Installer.DefaultInstallDirectory(opt.Architecture);
                    opt.DesktopShortcut = !HasSwitch(args, "no-desktop");
                    opt.StartMenuShortcut = !HasSwitch(args, "no-startmenu");
                    opt.ShellIntegration = !HasSwitch(args, "no-shell");
                    opt.LaunchAfterInstall = HasSwitch(args, "launch");
                    Installer.Install(opt, null);
                    return 0;
                }
                catch (Exception ex)
                {
                    WriteError(ex);
                    return 1;
                }
            }

            Application.Run(new SetupForm());
            return 0;        }

        private static bool HasSwitch(string[] args, string name)
        {
            if (args == null) return false;
            foreach (string raw in args)
            {
                if (raw == null) continue;
                string a = raw.Trim().Trim('"').ToLowerInvariant();
                if (a == "/" + name || a == "--" + name || a == "-" + name ||
                    a == "/" + name + "=true" || a == "--" + name + "=true")
                    return true;
            }
            return false;
        }

        private static string GetValue(string[] args, string name)
        {
            if (args == null) return null;
            foreach (string raw in args)
            {
                if (raw == null) continue;
                string a = raw.Trim().Trim('"');
                string lower = a.ToLowerInvariant();
                string p1 = "/" + name + "=";
                string p2 = "--" + name + "=";
                string p3 = "/" + name + ":";
                string p4 = "--" + name + ":";
                if (lower.StartsWith(p1)) return a.Substring(p1.Length).Trim('"');
                if (lower.StartsWith(p2)) return a.Substring(p2.Length).Trim('"');
                if (lower.StartsWith(p3)) return a.Substring(p3.Length).Trim('"');
                if (lower.StartsWith(p4)) return a.Substring(p4.Length).Trim('"');
            }
            return null;
        }

        private static void WriteError(Exception ex)
        {
            try
            {
                string log = Path.Combine(Path.GetTempPath(), "NovaOfficeSetup-error.txt");
                File.WriteAllText(log, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n" + ex);
            }
            catch { }
        }
    }
}

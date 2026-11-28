using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Threading;
using Microsoft.Win32;
using System.Windows.Forms;

namespace NovaOfficeSetup
{
    internal static class SetupInfo
    {
        public const string Product = "NOVA OFFICE";
        public const string Version = "1.19.2";
        public const string Publisher = "NOVA OFFICE contributors";
        public const string License = "MIT";
        public const string SetupTitle = "NOVA OFFICE 安装程序";
        public const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\NovaOffice";
        public const string ProductKey = @"Software\NOVA OFFICE";
    }

    internal sealed class InstallOptions
    {
        public string Architecture;
        public string Directory;
        public bool DesktopShortcut = true;
        public bool StartMenuShortcut = true;
        public bool ShellIntegration = true;
        public bool LaunchAfterInstall;
    }

    /// <summary>
    /// 安装/卸载引擎。安装器本身固定为 x86，可在 32 位和 64 位 Windows 上运行；
    /// 实际安装的 NOVA OFFICE 程序按系统架构选择 x86 或 x64 原生包。
    /// </summary>
    internal static class Installer
    {
        private const string ExeName = "NovaOffice.exe";
        private const string UninstallerName = "Uninstall.exe";
        private const string PayloadPrefix = "NovaOffice.Payload.";

        public static bool Is64BitOs
        {
            get { return Environment.Is64BitOperatingSystem; }
        }

        public static string AutoArchitecture
        {
            get { return Is64BitOs ? "x64" : "x86"; }
        }

        public static string OsLabel
        {
            get { return Is64BitOs ? SetupLang.T("win64") : SetupLang.T("win32"); }
        }

        public static string ArchitectureLabel(string arch)
        {
            return arch == "x64" ? SetupLang.T("x64native") : SetupLang.T("x86native");
        }

        public static string DefaultInstallDirectory(string arch)
        {
            string root;
            if (arch == "x64" && Is64BitOs)
            {
                root = Environment.GetEnvironmentVariable("ProgramW6432");
                if (string.IsNullOrEmpty(root)) root = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            }
            else if (arch == "x86" && Is64BitOs)
            {
                root = Environment.GetEnvironmentVariable("ProgramFiles(x86)");
                if (string.IsNullOrEmpty(root)) root = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            }
            else
            {
                root = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            }
            if (string.IsNullOrEmpty(root)) root = @"C:\Program Files";
            return Path.Combine(root, "NOVA Office");
        }

        public static bool IsRunning()
        {
            try
            {
                return Process.GetProcessesByName("NovaOffice").Length > 0;
            }
            catch { return false; }
        }

        public static void CloseRunning()
        {
            foreach (var p in Process.GetProcessesByName("NovaOffice"))
            {
                try
                {
                    if (p.HasExited) continue;
                    p.CloseMainWindow();
                    if (!p.WaitForExit(3500))
                    {
                        try { p.Kill(); p.WaitForExit(2500); } catch { }
                    }
                }
                catch { }
                finally { try { p.Dispose(); } catch { } }
            }
        }

        public static void Install(InstallOptions opt, Action<int, string> report)
        {
            if (opt == null) throw new ArgumentNullException("opt");
            if (string.IsNullOrWhiteSpace(opt.Architecture)) opt.Architecture = AutoArchitecture;
            if (opt.Architecture != "x86" && opt.Architecture != "x64")
                throw new ArgumentException("未知架构：" + opt.Architecture);
            if (string.IsNullOrWhiteSpace(opt.Directory))
                opt.Directory = DefaultInstallDirectory(opt.Architecture);

            string dir = Path.GetFullPath(opt.Directory.Trim());
            string root = Path.GetPathRoot(dir);
            if (string.IsNullOrEmpty(root) || string.Equals(dir.TrimEnd('\\', '/'), root.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException(SetupLang.T("rootDir"));
            opt.Directory = dir.TrimEnd('\\', '/');

            if (IsRunning())
                throw new InvalidOperationException(SetupLang.T("stillRunning"));

            if (report == null) report = delegate { };
            report(0, SetupLang.T("prep"));

            string temp = Path.Combine(Path.GetTempPath(), "NovaOfficeSetup-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(temp);
            try
            {
                report(8, SetupLang.P("unpack", opt.Architecture));
                ExtractPayload(opt.Architecture, temp);
                if (!File.Exists(Path.Combine(temp, ExeName)))
                    throw new InvalidDataException("安装包缺少 " + ExeName);

                report(28, SetupLang.P("writing"));
                Directory.CreateDirectory(opt.Directory);
                CopyPayload(temp, opt.Directory);

                report(55, SetupLang.P("uninstaller"));
                CopyUninstaller(opt.Directory);

                report(68, SetupLang.P("shortcuts"));
                if (opt.DesktopShortcut || opt.StartMenuShortcut)
                    CreateShortcuts(opt.Directory, opt.DesktopShortcut, opt.StartMenuShortcut);

                report(82, SetupLang.P("uninstallInfo"));
                WriteRegistry(opt.Directory, opt.Architecture);

                report(91, SetupLang.P("shell"));
                if (opt.ShellIntegration)
                    RunNova(opt.Directory, "--register-silent");

                report(100, SetupLang.P("complete"));
            }
            finally
            {
                TryDeleteDirectory(temp);
            }
        }

        public static string FindInstallDirectory()
        {
            foreach (var view in RegistryViews())
            {
                try
                {
                    using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (var key = baseKey.OpenSubKey(SetupInfo.ProductKey))
                    {
                        if (key == null) continue;
                        string dir = key.GetValue("InstallDir") as string;
                        if (!string.IsNullOrEmpty(dir) && File.Exists(Path.Combine(dir, ExeName)))
                            return dir;
                    }
                }
                catch { }
            }
            return null;
        }

        public static void Uninstall(string dir, bool silent, Action<int, string> report)
        {
            if (string.IsNullOrWhiteSpace(dir)) dir = FindInstallDirectory();
            if (string.IsNullOrWhiteSpace(dir))
                throw new InvalidOperationException("未找到 NOVA OFFICE 的安装位置。");

            dir = Path.GetFullPath(dir.Trim()).TrimEnd('\\', '/');
            if (report == null) report = delegate { };
            report(0, SetupLang.P("uninstallPrep"));

            if (IsRunning()) CloseRunning();

            string exe = Path.Combine(dir, ExeName);
            if (File.Exists(exe))
            {
                report(18, SetupLang.P("removingShell"));
                try { RunNova(dir, "--unregister-silent"); } catch { }
            }

            report(38, SetupLang.P("removingShortcuts"));
            RemoveShortcuts();

            report(52, SetupLang.P("cleaningInfo"));
            RemoveRegistry();

            report(70, SetupLang.P("removingFiles"));
            DeleteProgramFiles(dir);

            report(92, SetupLang.P("finishing"));
            ScheduleSelfDelete(dir);
            report(100, SetupLang.P("uninstallDone"));
        }

        public static string VerifyPayload(string outputFile)
        {
            var sb = new StringBuilder();
            sb.AppendLine("SETUP_MACHINE=" + PeMachine(Application.ExecutablePath));
            sb.AppendLine("SETUP_IS64=" + Environment.Is64BitProcess);
            sb.AppendLine("OS_IS64=" + Is64BitOs);
            sb.AppendLine("AUTO_ARCH=" + AutoArchitecture);
            sb.AppendLine("DEFAULT_DIR=" + DefaultInstallDirectory(AutoArchitecture));

            foreach (string arch in new string[] { "x86", "x64" })
            {
                string temp = Path.Combine(Path.GetTempPath(), "NovaOfficeVerify-" + arch + "-" + Guid.NewGuid().ToString("N"));
                try
                {
                    ExtractPayload(arch, temp);
                    string exe = Path.Combine(temp, ExeName);
                    var vi = FileVersionInfo.GetVersionInfo(exe);
                    sb.AppendLine(arch.ToUpperInvariant() + "_EXE=" + exe);
                    sb.AppendLine(arch.ToUpperInvariant() + "_SIZE=" + new FileInfo(exe).Length);
                    sb.AppendLine(arch.ToUpperInvariant() + "_MACHINE=" + PeMachine(exe));
                    sb.AppendLine(arch.ToUpperInvariant() + "_VERSION=" + vi.FileVersion);
                    sb.AppendLine(arch.ToUpperInvariant() + "_TEMPLATES=" + Directory.GetFiles(Path.Combine(temp, "Templates"), "*.nv*").Length);
                    sb.AppendLine(arch.ToUpperInvariant() + "_LICENSE=" + File.Exists(Path.Combine(temp, "LICENSE")));
                }
                catch (Exception ex)
                {
                    sb.AppendLine(arch.ToUpperInvariant() + "_ERROR=" + ex.Message);
                }
                finally
                {
                    TryDeleteDirectory(temp);
                }
            }

            if (!string.IsNullOrEmpty(outputFile))
            {
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outputFile)));
                    File.WriteAllText(outputFile, sb.ToString(), new UTF8Encoding(true));
                }
                catch { }
            }
            return sb.ToString();
        }

        public static string PeMachine(string path)
        {
            try
            {
                using (var fs = File.OpenRead(path))
                using (var br = new BinaryReader(fs))
                {
                    fs.Position = 0x3C;
                    int pe = br.ReadInt32();
                    fs.Position = pe + 4;
                    ushort machine = br.ReadUInt16();
                    if (machine == 0x014c) return "x86";
                    if (machine == 0x8664) return "x64";
                    return "0x" + machine.ToString("X4");
                }
            }
            catch { return "unknown"; }
        }

        private static IEnumerable<RegistryView> RegistryViews()
        {
            if (Is64BitOs)
            {
                yield return RegistryView.Registry64;
                yield return RegistryView.Registry32;
            }
            else
            {
                yield return RegistryView.Registry32;
            }
        }

        private static RegistryView ViewFor(string arch)
        {
            return arch == "x64" && Is64BitOs ? RegistryView.Registry64 : RegistryView.Registry32;
        }

        private static void ExtractPayload(string arch, string targetDir)
        {
            string resource = PayloadPrefix + arch + ".zip";
            using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resource))
            {
                if (stream == null) throw new InvalidDataException("找不到内嵌程序包：" + resource);
                string zip = Path.Combine(Path.GetTempPath(), "NovaOfficePayload-" + Guid.NewGuid().ToString("N") + ".zip");
                try
                {
                    using (var fs = File.Create(zip)) stream.CopyTo(fs);
                    ZipFile.ExtractToDirectory(zip, targetDir);
                }
                finally
                {
                    try { if (File.Exists(zip)) File.Delete(zip); } catch { }
                }
            }
        }

        private static void CopyPayload(string source, string destination)
        {
            Directory.CreateDirectory(destination);
            foreach (string file in Directory.GetFiles(source, "*", SearchOption.AllDirectories))
            {
                string rel = file.Substring(source.Length).TrimStart('\\', '/');
                string target = Path.Combine(destination, rel);
                bool template = rel.StartsWith("Templates" + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
                if (template && File.Exists(target)) continue;
                Directory.CreateDirectory(Path.GetDirectoryName(target));
                File.Copy(file, target, true);
            }
        }

        private static void CopyUninstaller(string dir)
        {
            string src = Application.ExecutablePath;
            string dst = Path.Combine(dir, UninstallerName);
            if (string.Equals(Path.GetFullPath(src), Path.GetFullPath(dst), StringComparison.OrdinalIgnoreCase)) return;
            if (File.Exists(dst))
            {
                try { File.SetAttributes(dst, FileAttributes.Normal); } catch { }
            }
            File.Copy(src, dst, true);
        }

        private static void CreateShortcuts(string dir, bool desktop, bool startMenu)
        {
            string exe = Path.Combine(dir, ExeName);
            string uninstaller = Path.Combine(dir, UninstallerName);

            if (desktop)
            {
                string desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
                if (string.IsNullOrEmpty(desktopDir)) desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                if (!string.IsNullOrEmpty(desktopDir))
                    CreateShortcut(Path.Combine(desktopDir, SetupInfo.Product + ".lnk"), exe, "", dir, "NOVA OFFICE 十语办公套件");
            }

            if (startMenu)
            {
                string programs = Environment.GetFolderPath(Environment.SpecialFolder.CommonPrograms);
                if (string.IsNullOrEmpty(programs)) programs = Environment.GetFolderPath(Environment.SpecialFolder.Programs);
                if (!string.IsNullOrEmpty(programs))
                {
                    string folder = Path.Combine(programs, SetupInfo.Product);
                    Directory.CreateDirectory(folder);
                    CreateShortcut(Path.Combine(folder, SetupInfo.Product + ".lnk"), exe, "", dir, "NOVA OFFICE 十语办公套件");
                    CreateShortcut(Path.Combine(folder, "卸载 " + SetupInfo.Product + ".lnk"), uninstaller, "/uninstall", dir, "卸载 NOVA OFFICE");
                }
            }
        }

        private static void CreateShortcut(string link, string target, string arguments, string workingDir, string description)
        {
            object shell = null;
            object shortcut = null;
            try
            {
                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null) return;
                shell = Activator.CreateInstance(shellType);
                shortcut = shellType.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { link });
                Type linkType = shortcut.GetType();
                linkType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { target });
                linkType.InvokeMember("Arguments", BindingFlags.SetProperty, null, shortcut, new object[] { arguments ?? "" });
                linkType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workingDir });
                linkType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { target + ",0" });
                linkType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { description });
                linkType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
            }
            catch { }
            finally
            {
                try { if (shortcut != null) System.Runtime.InteropServices.Marshal.FinalReleaseComObject(shortcut); } catch { }
                try { if (shell != null) System.Runtime.InteropServices.Marshal.FinalReleaseComObject(shell); } catch { }
            }
        }

        private static void WriteRegistry(string dir, string arch)
        {
            RemoveRegistry();
            var view = ViewFor(arch);
            using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
            {
                using (var uninstall = baseKey.CreateSubKey(SetupInfo.UninstallKey))
                {
                    if (uninstall == null) throw new InvalidOperationException("无法写入卸载信息。");
                    string exe = Path.Combine(dir, ExeName);
                    string uninstaller = Path.Combine(dir, UninstallerName);
                    uninstall.SetValue("DisplayName", SetupInfo.Product + " " + SetupInfo.Version + " (" + arch + ")");
                    uninstall.SetValue("DisplayVersion", SetupInfo.Version);
                    uninstall.SetValue("Publisher", SetupInfo.Publisher);
                    uninstall.SetValue("InstallLocation", dir);
                    uninstall.SetValue("DisplayIcon", exe + ",0");
                    uninstall.SetValue("UninstallString", "\"" + uninstaller + "\" /uninstall");
                    uninstall.SetValue("QuietUninstallString", "\"" + uninstaller + "\" /uninstall /silent");
                    uninstall.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                    uninstall.SetValue("EstimatedSize", (int)Math.Max(1, (GetDirectorySize(dir) / 1024)));
                    uninstall.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    uninstall.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                    uninstall.SetValue("Comments", "NOVA OFFICE 十语办公套件 · MIT 开源");
                }
                using (var product = baseKey.CreateSubKey(SetupInfo.ProductKey))
                {
                    if (product != null)
                    {
                        product.SetValue("InstallDir", dir);
                        product.SetValue("Architecture", arch);
                        product.SetValue("Version", SetupInfo.Version);
                        product.SetValue("Uninstaller", Path.Combine(dir, UninstallerName));
                    }
                }
            }
        }

        private static void RemoveRegistry()
        {
            foreach (var view in RegistryViews())
            {
                try
                {
                    using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    {
                        baseKey.DeleteSubKeyTree(SetupInfo.UninstallKey, false);
                        baseKey.DeleteSubKeyTree(SetupInfo.ProductKey, false);
                    }
                }
                catch { }
            }
        }

        private static void RemoveShortcuts()
        {
            string desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
            if (string.IsNullOrEmpty(desktopDir)) desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            if (!string.IsNullOrEmpty(desktopDir))
                TryDeleteFile(Path.Combine(desktopDir, SetupInfo.Product + ".lnk"));

            string programs = Environment.GetFolderPath(Environment.SpecialFolder.CommonPrograms);
            if (string.IsNullOrEmpty(programs)) programs = Environment.GetFolderPath(Environment.SpecialFolder.Programs);
            if (!string.IsNullOrEmpty(programs))
                TryDeleteDirectory(Path.Combine(programs, SetupInfo.Product));
        }

        private static void DeleteProgramFiles(string dir)
        {
            string uninstaller = Path.GetFullPath(Path.Combine(dir, UninstallerName));
            try
            {
                foreach (string file in Directory.GetFiles(dir, "*", SearchOption.AllDirectories))
                {
                    if (string.Equals(Path.GetFullPath(file), uninstaller, StringComparison.OrdinalIgnoreCase)) continue;
                    TryDeleteFile(file);
                }
                foreach (string sub in Directory.GetDirectories(dir, "*", SearchOption.AllDirectories))
                {
                    if (string.Equals(Path.GetFullPath(sub), Path.GetDirectoryName(uninstaller), StringComparison.OrdinalIgnoreCase)) continue;
                    try { if (Directory.GetFileSystemEntries(sub).Length == 0) Directory.Delete(sub); } catch { }
                }
            }
            catch { }
        }

        private static void ScheduleSelfDelete(string dir)
        {
            try
            {
                string uninstaller = Path.Combine(dir, UninstallerName);
                string batch = Path.Combine(Path.GetTempPath(), "NovaOffice-Uninstall-" + Guid.NewGuid().ToString("N") + ".cmd");
                string text =
                    "@echo off\r\n" +
                    "ping 127.0.0.1 -n 3 >nul\r\n" +
                    "del /f /q \"" + uninstaller + "\" >nul 2>&1\r\n" +
                    "rmdir /s /q \"" + dir + "\" >nul 2>&1\r\n" +
                    "del /f /q \"%~f0\" >nul 2>&1\r\n";
                File.WriteAllText(batch, text, Encoding.Default);
                var psi = new ProcessStartInfo("cmd.exe", "/c \"" + batch + "\"");
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.WindowStyle = ProcessWindowStyle.Hidden;
                Process.Start(psi);
            }
            catch { }
        }

        private static void RunNova(string dir, string arguments)
        {
            string exe = Path.Combine(dir, ExeName);
            if (!File.Exists(exe)) return;
            var psi = new ProcessStartInfo(exe, arguments);
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WorkingDirectory = dir;
            using (var p = Process.Start(psi))
            {
                if (p == null) return;
                if (!p.WaitForExit(20000))
                {
                    try { p.Kill(); } catch { }
                }
            }
        }

        private static long GetDirectorySize(string dir)
        {
            long total = 0;
            try
            {
                foreach (string f in Directory.GetFiles(dir, "*", SearchOption.AllDirectories))
                {
                    try { total += new FileInfo(f).Length; } catch { }
                }
            }
            catch { }
            return total;
        }

        private static void TryDeleteFile(string path)
        {
            try { if (File.Exists(path)) { File.SetAttributes(path, FileAttributes.Normal); File.Delete(path); } } catch { }
        }

        private static void TryDeleteDirectory(string path)
        {
            try { if (Directory.Exists(path)) Directory.Delete(path, true); } catch { }
        }
    }
}









using System;
using System.IO;

namespace NovaOffice.Core
{
    /// <summary>产品与开源发布信息。发布到 GitHub 前只需改 RepoUrl / Copyright。</summary>
    public static class AppInfo
    {
        public const string Product = "NOVA OFFICE";
        public const string Version = "1.19.2";
        public const string VersionFull = "1.19.2.0";
        public const string Tagline = "C# / .NET Framework 4.8 / GDI+ desktop office suite";
        public const string License = "MIT";
        public const string Copyright = "Copyright (c) 2026 NOVA OFFICE contributors";
        public const string Maintainer = "NOVA OFFICE contributors";

        /// <summary>当前进程实际运行架构：x86 / x64。AnyCPU 在 64 位系统上也会返回 x64。</summary>
        public static string ProcessArchitecture
        {
            get { return IntPtr.Size == 8 ? "x64" : "x86"; }
        }

        // TODO: 发布到 GitHub 时替换成你的真实仓库地址，例如 https://github.com/yourname/NovaOffice
        public const string DefaultRepositoryUrl = "https://github.com/your-github-username/NovaOffice";

        public static string RepositoryUrl
        {
            get
            {
                try
                {
                    string overrideFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                        "NovaOffice", "repo-url.txt");
                    if (File.Exists(overrideFile))
                    {
                        string u = File.ReadAllText(overrideFile).Trim();
                        if (u.StartsWith("https://github.com/", StringComparison.OrdinalIgnoreCase)) return u;
                    }
                }
                catch { }
                return DefaultRepositoryUrl;
            }
        }

        public static string LicensePath
        {
            get
            {
                string[] candidates = new string[]
                {
                    Path.Combine(ApplicationStartupPath(), "LICENSE"),
                    Path.Combine(ApplicationStartupPath(), "..", "LICENSE"),
                    Path.Combine(ApplicationStartupPath(), "..", "..", "LICENSE"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice", "LICENSE")
                };
                foreach (string p in candidates)
                {
                    try { if (File.Exists(p)) return Path.GetFullPath(p); } catch { }
                }
                return null;
            }
        }

        private static string ApplicationStartupPath()
        {
            try { return System.Windows.Forms.Application.StartupPath; }
            catch { return AppDomain.CurrentDomain.BaseDirectory; }
        }

        public const string LicenseText =
@"MIT License

Copyright (c) 2026 NOVA OFFICE contributors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the ""Software""), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED ""AS IS"", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.";
    }
}









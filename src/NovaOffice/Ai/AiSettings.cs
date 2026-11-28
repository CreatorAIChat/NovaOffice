using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace NovaOffice.Ai
{
    public class AiPreset
    {
        public string Name;
        public string Endpoint;
        public string Model;
        public string Hint;
        public bool Local;

        public AiPreset(string name, string endpoint, string model, string hint, bool local)
        {
            Name = name; Endpoint = endpoint; Model = model; Hint = hint; Local = local;
        }
    }

    /// <summary>AI 连接配置：API Key 使用 Windows DPAPI 按当前用户加密，不落明文。</summary>
    public class AiSettings
    {
        public string Provider = "OpenAI";
        public string Endpoint = "https://api.openai.com/v1/chat/completions";
        public string Model = "gpt-4o-mini";
        public string ApiKey = "";
        public double Temperature = 0.7;
        public int MaxTokens = 4096;

        public static readonly AiPreset[] Presets =
        {
            new AiPreset("OpenAI", "https://api.openai.com/v1/chat/completions", "gpt-4o-mini",
                "云端 API，需要 OpenAI API Key", false),
            new AiPreset("DeepSeek", "https://api.deepseek.com/v1/chat/completions", "deepseek-chat",
                "云端 API，兼容 OpenAI 协议", false),
            new AiPreset("智谱 GLM", "https://open.bigmodel.cn/api/paas/v4/chat/completions", "glm-4-flash",
                "云端 API，智谱开放平台 Key", false),
            new AiPreset("Ollama 本地", "http://127.0.0.1:11434/v1/chat/completions", "qwen2.5:7b",
                "本地模型，先 ollama pull qwen2.5:7b", true),
            new AiPreset("LM Studio", "http://127.0.0.1:1234/v1/chat/completions", "local-model",
                "本地模型，LM Studio 开启本地服务", true),
            new AiPreset("自定义", "", "", "填写任意 OpenAI 兼容端点", false)
        };

        public bool IsLocal
        {
            get
            {
                string e = Endpoint ?? "";
                return e.Contains("127.0.0.1") || e.Contains("localhost") || e.Contains("0.0.0.0");
            }
        }

        private static string Dir
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return dir;
            }
        }

        private static string FilePath { get { return Path.Combine(Dir, "ai-config.txt"); } }

        public static AiSettings Load()
        {
            var s = new AiSettings();
            try
            {
                if (!File.Exists(FilePath)) return s;
                foreach (var line in File.ReadAllLines(FilePath, Encoding.UTF8))
                {
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();
                    if (k == "provider") s.Provider = v;
                    else if (k == "endpoint") s.Endpoint = v;
                    else if (k == "model") s.Model = v;
                    else if (k == "temperature") { double d; if (double.TryParse(v, out d)) s.Temperature = d; }
                    else if (k == "maxtokens") { int n; if (int.TryParse(v, out n)) s.MaxTokens = n; }
                    else if (k == "key")
                    {
                        try
                        {
                            byte[] data = Convert.FromBase64String(v);
                            byte[] plain = ProtectedData.Unprotect(data, null, DataProtectionScope.CurrentUser);
                            s.ApiKey = Encoding.UTF8.GetString(plain);
                        }
                        catch { s.ApiKey = ""; }
                    }
                }
            }
            catch { }
            return s;
        }

        public void Save()
        {
            try
            {
                string keyLine = "";
                if (!string.IsNullOrEmpty(ApiKey))
                {
                    try
                    {
                        byte[] data = ProtectedData.Protect(Encoding.UTF8.GetBytes(ApiKey), null, DataProtectionScope.CurrentUser);
                        keyLine = Convert.ToBase64String(data);
                    }
                    catch { keyLine = ""; }
                }
                var sb = new StringBuilder();
                sb.AppendLine("provider=" + Provider);
                sb.AppendLine("endpoint=" + Endpoint);
                sb.AppendLine("model=" + Model);
                sb.AppendLine("temperature=" + Temperature.ToString("0.##"));
                sb.AppendLine("maxtokens=" + MaxTokens);
                sb.AppendLine("key=" + keyLine);
                File.WriteAllText(FilePath, sb.ToString(), new UTF8Encoding(false));
            }
            catch { }
        }

        public AiSettings Clone()
        {
            return new AiSettings
            {
                Provider = Provider, Endpoint = Endpoint, Model = Model, ApiKey = ApiKey,
                Temperature = Temperature, MaxTokens = MaxTokens
            };
        }

        public string Validate()
        {
            if (string.IsNullOrWhiteSpace(Endpoint)) return "请填写 API 端点";
            if (!Endpoint.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                !Endpoint.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                return "API 端点必须以 http:// 或 https:// 开头";
            if (string.IsNullOrWhiteSpace(Model)) return "请填写模型名称";
            if (!IsLocal && string.IsNullOrWhiteSpace(ApiKey)) return "云端 API 需要填写 API Key";
            return null;
        }

        public static AiPreset FindPreset(string name)
        {
            foreach (var p in Presets) if (p.Name == name) return p;
            return null;
        }
    }
}

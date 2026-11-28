using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Security;
using System.Text;

namespace NovaOffice.Ai
{
    public class AiException : Exception
    {
        public AiException(string message) : base(message) { }
    }

    /// <summary>OpenAI Chat Completions 兼容客户端；云端 API 与本地模型共用同一协议。</summary>
    public static class AiClient
    {
        private static int _tlsReady;

        private static void EnsureTls()
        {
            if (_tlsReady == 1) return;
            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11;
            }
            catch { }
            _tlsReady = 1;
        }

        public static string NormalizeEndpoint(string endpoint)
        {
            string e = (endpoint ?? "").Trim();
            if (e.Length == 0) return e;
            e = e.TrimEnd('/');
            if (e.EndsWith("/v1", StringComparison.OrdinalIgnoreCase)) e += "/chat/completions";
            return e;
        }

        public static string Chat(AiSettings s, string systemPrompt, string userPrompt, int maxTokens, double temperature)
        {
            if (s == null) throw new AiException("缺少 AI 配置");
            EnsureTls();

            string endpoint = NormalizeEndpoint(s.Endpoint);
            if (string.IsNullOrWhiteSpace(endpoint)) throw new AiException("请填写 API 端点");

            string body = "{\"model\":\"" + AiJson.Escape(s.Model) + "\",\"stream\":false," +
                          "\"temperature\":" + Math.Max(0, Math.Min(2, temperature)).ToString("0.##") + "," +
                          "\"max_tokens\":" + Math.Max(16, maxTokens) + "," +
                          "\"messages\":[{\"role\":\"system\",\"content\":\"" + AiJson.Escape(systemPrompt) + "\"}," +
                          "{\"role\":\"user\",\"content\":\"" + AiJson.Escape(userPrompt) + "\"}]}";

            var req = (HttpWebRequest)WebRequest.Create(endpoint);
            req.Method = "POST";
            req.ContentType = "application/json";
            req.Accept = "application/json";
            req.UserAgent = "NOVA Office/1.2";
            req.Timeout = 180000;
            req.ReadWriteTimeout = 180000;
            req.KeepAlive = false;
            if (!string.IsNullOrEmpty(s.ApiKey))
                req.Headers["Authorization"] = "Bearer " + s.ApiKey;

            byte[] data = Encoding.UTF8.GetBytes(body);
            req.ContentLength = data.Length;
            try
            {
                using (var stream = req.GetRequestStream())
                {
                    stream.Write(data, 0, data.Length);
                    stream.Flush();
                }
            }
            catch (WebException ex)
            {
                throw new AiException(Friendly(ex, "无法连接 AI 端点"));
            }

            string responseText = "";
            try
            {
                using (var resp = (HttpWebResponse)req.GetResponse())
                using (var rs = resp.GetResponseStream())
                using (var sr = new StreamReader(rs, Encoding.UTF8))
                    responseText = sr.ReadToEnd();
            }
            catch (WebException ex)
            {
                string detail = "";
                try
                {
                    if (ex.Response != null)
                    {
                        using (var rs = ex.Response.GetResponseStream())
                        using (var sr = new StreamReader(rs, Encoding.UTF8))
                            detail = sr.ReadToEnd();
                        ex.Response.Close();
                    }
                }
                catch { }
                throw new AiException(Friendly(ex, "AI 请求失败", detail));
            }

            return ExtractContent(responseText);
        }

        public static string ExtractContent(string responseText)
        {
            object rootObj;
            try { rootObj = AiJson.Parse(responseText); }
            catch { throw new AiException("AI 返回的不是有效 JSON：" + Clip(responseText)); }
            var root = AiJson.Obj(rootObj);
            if (root == null) throw new AiException("AI 返回格式异常");

            var err = AiJson.Obj(root.ContainsKey("error") ? root["error"] : null);
            if (err != null)
                throw new AiException("AI 端点错误：" + AiJson.Str(err, "message", "未知错误"));

            var choices = AiJson.Arr(root.ContainsKey("choices") ? root["choices"] : null);
            if (choices != null && choices.Count > 0)
            {
                var ch = AiJson.Obj(choices[0]);
                var msg = AiJson.Obj(ch != null && ch.ContainsKey("message") ? ch["message"] : null);
                if (msg != null)
                {
                    string c = ContentToString(msg.ContainsKey("content") ? msg["content"] : null);
                    if (!string.IsNullOrEmpty(c)) return c;
                }
                string text = AiJson.Str(ch, "text");
                if (!string.IsNullOrEmpty(text)) return text;
            }

            // Ollama / 部分本地服务的原生返回
            var om = AiJson.Obj(root.ContainsKey("message") ? root["message"] : null);
            if (om != null)
            {
                string c = ContentToString(om.ContainsKey("content") ? om["content"] : null);
                if (!string.IsNullOrEmpty(c)) return c;
            }

            throw new AiException("AI 返回中没有可用内容");
        }

        private static string ContentToString(object content)
        {
            if (content == null) return "";
            if (content is string) return (string)content;
            var arr = AiJson.Arr(content);
            if (arr != null)
            {
                var sb = new StringBuilder();
                foreach (var it in arr)
                {
                    var o = AiJson.Obj(it);
                    if (o != null) sb.Append(AiJson.Str(o, "text"));
                    else if (it is string) sb.Append((string)it);
                }
                return sb.ToString();
            }
            return "";
        }

        private static string Friendly(WebException ex, string prefix, string body = null)
        {
            string msg = prefix;
            if (ex != null && ex.Message.Length > 0) msg += "：" + ex.Message;
            if (!string.IsNullOrEmpty(body))
            {
                string detail = body;
                try
                {
                    var o = AiJson.Obj(AiJson.Parse(body));
                    var e = AiJson.Obj(o != null && o.ContainsKey("error") ? o["error"] : null);
                    if (e != null) detail = AiJson.Str(e, "message", detail);
                }
                catch { }
                if (detail.Length > 600) detail = detail.Substring(0, 600) + "…";
                msg += "\n\n端点返回：" + detail;
            }
            return msg;
        }

        private static string Clip(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace("\r", " ").Replace("\n", " ");
            return s.Length > 400 ? s.Substring(0, 400) + "…" : s;
        }
    }
}

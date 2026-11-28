using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using NovaOffice.Ai;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Slide;

internal static class M4Probe
{
    private static int _fails;
    private static TcpListener _listener;

    private static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : " :: " + detail));
        if (!ok) _fails++;
    }

    private static string Choice(string content)
    {
        return "{\"choices\":[{\"message\":{\"content\":\"" + AiJson.Escape(content) + "\"}}]}";
    }

    private static void Serve()
    {
        for (int i = 0; i < 4; i++)
        {
            using (var client = _listener.AcceptTcpClient())
            {
                client.ReceiveTimeout = 10000;
                var ns = client.GetStream();
                var all = new MemoryStream();
                byte[] buf = new byte[4096];
                int headerEnd = -1, len = -1;
                while (true)
                {
                    int n = ns.Read(buf, 0, buf.Length);
                    if (n <= 0) break;
                    all.Write(buf, 0, n);
                    if (headerEnd < 0)
                    {
                        string sofar = Encoding.UTF8.GetString(all.ToArray());
                        int idx = sofar.IndexOf("\r\n\r\n", StringComparison.Ordinal);
                        if (idx >= 0)
                        {
                            headerEnd = idx + 4;
                            foreach (string h in sofar.Substring(0, idx).Split('\n'))
                                if (h.ToLowerInvariant().StartsWith("content-length:"))
                                    len = int.Parse(h.Substring(15).Trim());
                        }
                    }
                    if (headerEnd >= 0 && len >= 0 && all.Length >= headerEnd + len) break;
                    if (headerEnd >= 0 && len < 0) break;
                }
                byte[] allBytes = all.ToArray();
                string body = "";
                if (headerEnd >= 0 && len > 0 && allBytes.Length >= headerEnd + len)
                    body = Encoding.UTF8.GetString(allBytes, headerEnd, len);

                string content;
                if (body.Contains("REQ_DOC"))
                {
                    content = "{\"title\":\"NOVA AI 测试文档\",\"subtitle\":\"自然语言生成\",\"sections\":[{\"heading\":\"背景\",\"paragraphs\":[\"NOVA OFFICE 正在把 AI 创作接入桌面办公套件。\",\"生成结果可以直接编辑并另存为 DOCX。\"],\"bullets\":[\"完全本机渲染\",\"不依赖 Office\"]},{\"heading\":\"下一步\",\"paragraphs\":[\"继续扩展模板与批量生成能力。\"],\"bullets\":[\"模板库\",\"表格分析\"]}]}";
                }
                else if (body.Contains("REQ_SHEET"))
                {
                    content = "{\"title\":\"2026 年第四季度销售汇总\",\"sheet_name\":\"Q4 销售\",\"headers\":[\"地区\",\"销售额\",\"增长率\"],\"rows\":[[\"华南\",120,0.15],[\"华东\",98,0.08],[\"华北\",76,0.12]],\"notes\":[\"数据为演示值\"]}";
                }
                else if (body.Contains("REQ_SLIDE"))
                {
                    content = "{\"title\":\"NOVA 智能创作\",\"subtitle\":\"从需求到演示文稿\",\"slides\":[{\"title\":\"能力\",\"bullets\":[\"文字文档生成\",\"电子表格生成\",\"演示文稿生成\"]},{\"title\":\"连接方式\",\"bullets\":[\"云端 OpenAI 兼容 API\",\"Ollama 本地模型\",\"LM Studio 本地模型\"]}]}";
                }
                else content = "OK";

                string resp = Choice(content);
                byte[] bytes = Encoding.UTF8.GetBytes(resp);
                string head = "HTTP/1.1 200 OK\r\nContent-Type: application/json; charset=utf-8\r\nContent-Length: " + bytes.Length + "\r\nConnection: close\r\n\r\n";
                byte[] hb = Encoding.UTF8.GetBytes(head);
                ns.Write(hb, 0, hb.Length);
                ns.Write(bytes, 0, bytes.Length);
                ns.Flush();
            }
        }
    }

    private static string Temp(string name)
    {
        string dir = Path.Combine(Path.GetTempPath(), "NovaOfficeProbe");
        if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
        return Path.Combine(dir, name);
    }

    [STAThread]
    private static int Main()
    {
        Console.WriteLine("NOVA OFFICE M4 AI PROBE");

        string config = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice", "ai-config.txt");
        byte[] oldConfig = File.Exists(config) ? File.ReadAllBytes(config) : null;
        try
        {
            var store = new AiSettings { Provider = "自定义", Endpoint = "http://127.0.0.1:18080/v1", Model = "mock", ApiKey = "sk-nova-probe-123" };
            store.Save();
            var loaded = AiSettings.Load();
            Check("DPAPI 配置回读", loaded.ApiKey == "sk-nova-probe-123" && loaded.Model == "mock", "key=" + loaded.ApiKey);
            string rawCfg = File.ReadAllText(config, Encoding.UTF8);
            Check("API Key 不明文落盘", !rawCfg.Contains("sk-nova-probe-123"), null);

            _listener = new TcpListener(IPAddress.Loopback, 18080);
            _listener.Start();
            var th = new Thread(Serve);
            th.IsBackground = true;
            th.Start();

            var s = new AiSettings { Provider = "自定义", Endpoint = "http://127.0.0.1:18080/v1", Model = "mock", ApiKey = "" };
            string reply = AiClient.Chat(s, "你是连接测试助手。", "只回复：OK", 16, 0);
            Check("本地兼容端点连接", reply.Trim() == "OK", reply);
            Check("端点补全 /v1/chat/completions", AiClient.NormalizeEndpoint("http://127.0.0.1:18080/v1").EndsWith("/chat/completions"), null);

            var doc = AiGenerator.Generate(s, "REQ_DOC 请生成一份关于 NOVA AI 的文字文档", AiOutputKind.Doc, null);
            Check("文档生成字节", doc.Bytes != null && doc.Bytes.Length > 1000, doc.Bytes == null ? "null" : doc.Bytes.Length.ToString());
            var dm = DocxIO.FromBytes(doc.Bytes);
            Check("文档 DOCX 回读", dm != null && dm.Paras.Count >= 5, dm == null ? "null" : dm.Paras.Count + " paras");
            Check("文档标题与要点", dm != null && ParaText(dm, 0).Contains("NOVA AI") && HasBullet(dm), dm == null ? "null" : ParaText(dm, 0));

            var sheet = AiGenerator.Generate(s, "REQ_SHEET 请生成一份 Q4 销售表", AiOutputKind.Sheet, null);
            var wb = XlsxIO.FromBytes(sheet.Bytes);
            var sh = wb.Current;
            Check("表格 XLSX 回读", sh != null && sh.Name == "Q4 销售", sh == null ? "null" : sh.Name);
            Check("表格标题合并与冻结", sh != null && sh.Merges.Count == 1 && sh.FreezeRows == 2, sh == null ? "null" : sh.Merges.Count + "/" + sh.FreezeRows);
            Check("表格数据与数值对齐", sh != null && sh.Get(1, 0, false).Raw == "地区" && sh.Get(2, 1, false).Raw == "120" && sh.StyleAt(2, 1, false).Align == CellAlign.Right, null);

            var slide = AiGenerator.Generate(s, "REQ_SLIDE 请生成一份 NOVA 智能创作演示文稿", AiOutputKind.Slide, null);
            string pptPath = Temp("m4-ai.pptx");
            File.WriteAllBytes(pptPath, slide.Bytes);
            var deck = PptxIO.Load(pptPath);
            Check("演示 PPTX 回读", deck != null && deck.Pages.Count == 4, deck == null ? "null" : deck.Pages.Count + " pages");
            Check("演示封面与内容页", deck != null && deck.Pages[1].Elements.Count >= 6 && ContainsText(deck.Pages[0], "NOVA 智能创作") && ContainsText(deck.Pages[3], "谢谢观看"), null);

            th.Join(5000);
            var bad = AiClient.ExtractContent("{\"choices\":[{\"message\":{\"content\":\"<<<\"}}]}");
            Check("异常内容不被吞掉", bad == "<<<", bad);
            try
            {
                AiClient.ExtractContent("{\"error\":{\"message\":\"invalid key\"}}");
                Check("错误体抛出", false, "no exception");
            }
            catch (AiException)
            {
                Check("错误体抛出", true, null);
            }
        }
        catch (Exception ex)
        {
            Check("探针异常", false, ex.ToString());
        }
        finally
        {
            try { if (_listener != null) _listener.Stop(); } catch { }
            try
            {
                if (oldConfig != null) File.WriteAllBytes(config, oldConfig);
                else if (File.Exists(config)) File.Delete(config);
            }
            catch { }
        }

        Console.WriteLine("FAILCOUNT=" + _fails);
        return _fails == 0 ? 0 : 1;
    }

    private static bool HasBullet(DocModel dm)
    {
        foreach (var p in dm.Paras) if (p.Bullet) return true;
        return false;
    }

    private static string ParaText(DocModel dm, int index)
    {
        if (dm == null || dm.Paras.Count <= index) return "";
        var sb = new StringBuilder();
        foreach (var r in dm.Paras[index].Runs) sb.Append(r.Text);
        return sb.ToString();
    }

    private static bool ContainsText(SlidePage page, string text)
    {
        foreach (var e in page.Elements) if (e.Text != null && e.Text.Contains(text)) return true;
        return false;
    }
}

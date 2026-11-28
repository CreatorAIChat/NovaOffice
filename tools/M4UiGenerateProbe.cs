using System;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using NovaOffice.Ai;
using NovaOffice.Doc;

internal static class M4UiGenerateProbe
{
    private static TcpListener _listener;
    private static int _requests;

    private static string Choice(string content)
    {
        return "{\"choices\":[{\"message\":{\"content\":\"" + AiJson.Escape(content) + "\"}}]}";
    }

    private static void Serve()
    {
        _listener.Start();
        for (int n = 0; n < 1; n++)
        {
            using (var c = _listener.AcceptTcpClient())
            {
                var ns = c.GetStream();
                var all = new MemoryStream();
                byte[] buf = new byte[8192];
                int end = -1, len = -1;
                while (true)
                {
                    int got = ns.Read(buf, 0, buf.Length);
                    if (got <= 0) break;
                    all.Write(buf, 0, got);
                    if (end < 0)
                    {
                        string s = Encoding.UTF8.GetString(all.ToArray());
                        int i = s.IndexOf("\r\n\r\n", StringComparison.Ordinal);
                        if (i >= 0)
                        {
                            end = i + 4;
                            foreach (string h in s.Substring(0, i).Split('\n'))
                                if (h.ToLowerInvariant().StartsWith("content-length:")) len = int.Parse(h.Substring(15).Trim());
                        }
                    }
                    if (end >= 0 && len >= 0 && all.Length >= end + len) break;
                }
                _requests++;
                string content = "{\"title\":\"UI 直出测试\",\"subtitle\":\"AiStudioForm 异步生成\",\"sections\":[{\"heading\":\"验证\",\"paragraphs\":[\"这条内容由 AI 工作台按钮触发生成。\"],\"bullets\":[\"无阻塞 UI\",\"生成后自动打开\"]}]}";
                byte[] body = Encoding.UTF8.GetBytes(Choice(content));
                byte[] head = Encoding.UTF8.GetBytes("HTTP/1.1 200 OK\r\nContent-Type: application/json; charset=utf-8\r\nContent-Length: " + body.Length + "\r\nConnection: close\r\n\r\n");
                ns.Write(head, 0, head.Length);
                ns.Write(body, 0, body.Length);
                ns.Flush();
            }
        }
    }

    [STAThread]
    private static int Main()
    {
        Application.EnableVisualStyles();
        string config = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice", "ai-config.txt");
        byte[] old = File.Exists(config) ? File.ReadAllBytes(config) : null;
        int fails = 0;
        try
        {
            _listener = new TcpListener(IPAddress.Loopback, 18080);
            var th = new Thread(Serve);
            th.IsBackground = true;
            th.Start();

            var f = new AiStudioForm();
            f.Show();
            foreach (Control c in f.Controls)
            {
                if (c.Name == "AiPrompt") ((TextBox)c).Text = "请生成一份 UI 直出测试文档";
                else if (c.Name == "AiEndpoint") ((TextBox)c).Text = "http://127.0.0.1:18080/v1";
                else if (c.Name == "AiModel") ((TextBox)c).Text = "mock";
                else if (c.Name == "AiKey") ((TextBox)c).Text = "";
            }
            Application.DoEvents();

            var start = typeof(AiStudioForm).GetMethod("StartGenerate", BindingFlags.Instance | BindingFlags.NonPublic);
            start.Invoke(f, null);

            for (int i = 0; i < 60 && f.Generated == null; i++)
            {
                Application.DoEvents();
                Thread.Sleep(50);
            }
            Console.WriteLine(f.Generated == null ? "FAIL UI 生成超时" : "PASS UI 生成完成 :: " + f.Generated.Summary);
            if (f.Generated == null) fails++;
            else
            {
                var dm = DocxIO.FromBytes(f.Generated.Bytes);
                bool ok = dm != null && dm.Paras.Count >= 3;
                Console.WriteLine((ok ? "PASS " : "FAIL ") + "UI 生成 DOCX 回读 :: " + (dm == null ? "null" : dm.Paras.Count.ToString()));
                if (!ok) fails++;
            }
            if (f.Visible) f.Close();
            th.Join(4000);
        }
        catch (Exception ex)
        {
            Console.WriteLine("FAIL 异常 :: " + ex.Message);
            fails++;
        }
        finally
        {
            try { if (_listener != null) _listener.Stop(); } catch { }
            try
            {
                if (old != null) File.WriteAllBytes(config, old);
                else if (File.Exists(config)) File.Delete(config);
            }
            catch { }
        }
        Console.WriteLine("FAILCOUNT=" + fails);
        return fails == 0 ? 0 : 1;
    }
}

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;

namespace NovaOffice.Notes
{
    public class NotePage
    {
        public string Title = "未命名页";
        public string Rtf = "";
        public DateTime Modified = DateTime.Now;
    }

    /// <summary>多页笔记模型，保存为 .nvnb（XML，RTF 以 Base64 保存，保留粗体/颜色/项目符号）。</summary>
    public class NoteBook
    {
        public string Title = "未命名笔记";
        public readonly List<NotePage> Pages = new List<NotePage>();

        public static NoteBook CreateBlank()
        {
            var nb = new NoteBook();
            nb.Pages.Add(new NotePage { Title = "第 1 页" });
            return nb;
        }

        public string ToXml()
        {
            var sb = new StringBuilder();
            var settings = new XmlWriterSettings { Indent = true, Encoding = new UTF8Encoding(false) };
            using (var w = XmlWriter.Create(sb, settings))
            {
                w.WriteStartDocument();
                w.WriteStartElement("nova-notebook");
                w.WriteAttributeString("version", "1");
                w.WriteAttributeString("title", Title ?? "");
                foreach (var p in Pages)
                {
                    w.WriteStartElement("page");
                    w.WriteAttributeString("title", p.Title ?? "");
                    w.WriteAttributeString("modified", p.Modified.ToString("s"));
                    w.WriteElementString("rtf", p.Rtf ?? "");
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
            return sb.ToString();
        }

        public static NoteBook FromXml(string xml)
        {
            var nb = new NoteBook();
            var doc = new XmlDocument();
            doc.LoadXml(xml);
            var root = doc.DocumentElement;
            nb.Title = root != null && root.HasAttribute("title") ? root.GetAttribute("title") : "未命名笔记";
            if (root != null)
            {
                foreach (XmlNode n in root.SelectNodes("page"))
                {
                    var p = new NotePage();
                    if (n.Attributes != null && n.Attributes["title"] != null) p.Title = n.Attributes["title"].Value;
                    var rtf = n.SelectSingleNode("rtf");
                    p.Rtf = rtf != null ? rtf.InnerText : "";
                    nb.Pages.Add(p);
                }
            }
            if (nb.Pages.Count == 0) nb.Pages.Add(new NotePage { Title = "第 1 页" });
            return nb;
        }

        public static void Save(NoteBook nb, string path)
        {
            File.WriteAllText(path, nb.ToXml(), new UTF8Encoding(false));
        }

        public static NoteBook Load(string path)
        {
            return FromXml(File.ReadAllText(path, Encoding.UTF8));
        }
    }
}

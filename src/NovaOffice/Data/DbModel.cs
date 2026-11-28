using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;

namespace NovaOffice.Data
{
    public class DbTable
    {
        public string Name = "表1";
        public readonly List<string> Columns = new List<string>();
        public readonly List<List<string>> Rows = new List<List<string>>();

        public DbTable Clone()
        {
            var t = new DbTable { Name = Name };
            t.Columns.AddRange(Columns);
            foreach (var r in Rows) t.Rows.Add(new List<string>(r));
            return t;
        }
    }

    public class DbDocument
    {
        public string Name = "未命名数据库";
        public readonly List<DbTable> Tables = new List<DbTable>();

        public static DbDocument CreateBlank()
        {
            var db = new DbDocument();
            var t = new DbTable { Name = "表1" };
            t.Columns.Add("ID"); t.Columns.Add("名称"); t.Columns.Add("数量"); t.Columns.Add("备注");
            t.Rows.Add(new List<string> { "1", "示例记录", "10", "" });
            db.Tables.Add(t);
            return db;
        }

        public string ToXml()
        {
            var sb = new StringBuilder();
            var settings = new XmlWriterSettings { Indent = true, Encoding = new UTF8Encoding(false) };
            using (var w = XmlWriter.Create(sb, settings))
            {
                w.WriteStartDocument();
                w.WriteStartElement("nova-database");
                w.WriteAttributeString("version", "1");
                w.WriteAttributeString("name", Name ?? "");
                foreach (var t in Tables)
                {
                    w.WriteStartElement("table");
                    w.WriteAttributeString("name", t.Name ?? "");
                    foreach (var c in t.Columns) w.WriteElementString("column", c);
                    foreach (var r in t.Rows)
                    {
                        w.WriteStartElement("row");
                        foreach (var c in r) w.WriteElementString("cell", c ?? "");
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndDocument();
            }
            return sb.ToString();
        }

        public static DbDocument FromXml(string xml)
        {
            var db = new DbDocument();
            var doc = new XmlDocument();
            doc.LoadXml(xml);
            var root = doc.DocumentElement;
            if (root == null) return CreateBlank();
            if (root.HasAttribute("name")) db.Name = root.GetAttribute("name");
            foreach (XmlNode tn in root.SelectNodes("table"))
            {
                var t = new DbTable();
                if (tn.Attributes != null && tn.Attributes["name"] != null) t.Name = tn.Attributes["name"].Value;
                foreach (XmlNode cn in tn.SelectNodes("column")) t.Columns.Add(cn.InnerText);
                foreach (XmlNode rn in tn.SelectNodes("row"))
                {
                    var cells = new List<string>();
                    foreach (XmlNode cn in rn.SelectNodes("cell")) cells.Add(cn.InnerText);
                    while (cells.Count < t.Columns.Count) cells.Add("");
                    t.Rows.Add(cells);
                }
                db.Tables.Add(t);
            }
            if (db.Tables.Count == 0) return CreateBlank();
            return db;
        }

        public static void Save(DbDocument db, string path)
        {
            File.WriteAllText(path, db.ToXml(), new UTF8Encoding(false));
        }

        public static DbDocument Load(string path)
        {
            return FromXml(File.ReadAllText(path, Encoding.UTF8));
        }
    }
}

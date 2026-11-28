using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Doc;
using NovaOffice.Sheet;
using NovaOffice.Mail;
using NovaOffice.Notes;
using NovaOffice.Data;
using NovaOffice.Publishing;

internal static class M11Probe
{
    private static int _fail;

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : " :: " + detail));
        if (!ok) _fail++;
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        string dir = "E:\\NovaOffice\\docs\\m11-probe";
        Directory.CreateDirectory(dir);
        try
        {
            // 1. 邮件 MIME 往返（中文主题 + 中文正文 + 中文附件名）
            var mail = MailDoc.CreateBlank();
            mail.From = "nova@example.com";
            mail.To = "user@example.com";
            mail.Subject = "测试邮件 · 中文主题";
            mail.Body = "这是正文。\n第二行包含附件。";
            mail.Attachments.Add(new MailAttachment { Name = "会议纪要.txt", Mime = "text/plain", Data = Encoding.UTF8.GetBytes("附件内容") });
            string eml = mail.ToEml();
            var ml = MailDoc.FromEml(eml);
            Check(ml.Subject == mail.Subject, "MAIL_SUBJECT", ml.Subject);
            Check(ml.Body.Contains("这是正文"), "MAIL_BODY", ml.Body.Replace("\r", "").Replace("\n", "|"));
            Check(ml.Attachments.Count == 1 && ml.Attachments[0].Name == "会议纪要.txt", "MAIL_ATTACHMENT", ml.Attachments.Count + "/" + (ml.Attachments.Count > 0 ? ml.Attachments[0].Name : "-"));
            string emlPath = Path.Combine(dir, "m11-mail.eml");
            File.WriteAllText(emlPath, eml, new UTF8Encoding(false));
            var me = new MailEditor();
            me.Size = new Size(900, 620);
            me.LoadFile(emlPath);
            Check(me.StatusInfo.Contains("1 个附件"), "MAIL_EDITOR_LOAD", me.StatusInfo);
            string eml2 = Path.Combine(dir, "m11-mail-resaved.eml");
            me.SaveTo(eml2);
            var ml2 = MailDoc.FromEml(File.ReadAllText(eml2, Encoding.UTF8));
            Check(ml2.Subject == ml.Subject && ml2.Attachments.Count == 1, "MAIL_EDITOR_RESAVE", ml2.Subject);
            me.CreateControl();
            using (var bmp = new Bitmap(900, 620)) { me.DrawToBitmap(bmp, new Rectangle(0, 0, 900, 620)); bmp.Save(Path.Combine(dir, "m11-mail-ui.png")); }

            // 2. 笔记多页 + RTF
            var nb = NoteBook.CreateBlank();
            nb.Title = "项目笔记";
            nb.Pages[0].Title = "首页";
            nb.Pages[0].Rtf = @"{\rtf1\ansi\deff0{\fonttbl{\f0 Microsoft YaHei;}}\f0\fs24 笔记正文\par}";
            nb.Pages.Add(new NotePage { Title = "第二页", Rtf = @"{\rtf1\ansi\deff0{\fonttbl{\f0 Microsoft YaHei;}}\f0\fs24 第二页内容\par}" });
            string nvb = Path.Combine(dir, "m11-notes.nvnb");
            NoteBook.Save(nb, nvb);
            var nb2 = NoteBook.Load(nvb);
            Check(nb2.Pages.Count == 2 && nb2.Pages[0].Title == "首页", "NOTES_MODEL", nb2.Pages.Count + "/" + nb2.Pages[0].Title);
            Check(nb2.Pages[1].Rtf.Contains("第二页内容"), "NOTES_RTF", nb2.Pages[1].Rtf.Length.ToString());
            var ne = new NotesEditor();
            ne.Size = new Size(900, 620);
            ne.LoadFile(nvb);
            Check(ne.StatusInfo.Contains("2 页"), "NOTES_EDITOR_LOAD", ne.StatusInfo);
            string nvb2 = Path.Combine(dir, "m11-notes-resaved.nvnb");
            ne.SaveTo(nvb2);
            Check(NoteBook.Load(nvb2).Pages.Count == 2, "NOTES_EDITOR_RESAVE", nvb2);
            ne.CreateControl();
            using (var bmp = new Bitmap(900, 620)) { ne.DrawToBitmap(bmp, new Rectangle(0, 0, 900, 620)); bmp.Save(Path.Combine(dir, "m11-notes-ui.png")); }

            // 3. 数据库多表 + 行列 + CSV
            var db = DbDocument.CreateBlank();
            db.Name = "库存库";
            db.Tables[0].Name = "库存";
            db.Tables[0].Rows.Add(new List<string> { "2", "螺栓", "120", "A 区" });
            var t2 = new DbTable { Name = "供应商" };
            t2.Columns.Add("名称"); t2.Columns.Add("联系人");
            t2.Rows.Add(new List<string> { "华东五金", "王工" });
            db.Tables.Add(t2);
            string nvdb = Path.Combine(dir, "m11-data.nvdb");
            DbDocument.Save(db, nvdb);
            var db2 = DbDocument.Load(nvdb);
            Check(db2.Tables.Count == 2 && db2.Tables[0].Rows.Count == 2, "DB_MODEL", db2.Tables.Count + "/" + db2.Tables[0].Rows.Count);
            Check(db2.Tables[1].Columns[1] == "联系人", "DB_COLUMN", db2.Tables[1].Columns[1]);
            var de = new DbEditor();
            de.Size = new Size(900, 620);
            de.LoadFile(nvdb);
            Check(de.StatusInfo.Contains("2 张表") && de.StatusInfo.Contains("2 行"), "DB_EDITOR_LOAD", de.StatusInfo);
            string nvdb2 = Path.Combine(dir, "m11-data-resaved.nvdb");
            de.SaveTo(nvdb2);
            Check(DbDocument.Load(nvdb2).Tables.Count == 2, "DB_EDITOR_RESAVE", nvdb2);
            de.CreateControl();
            using (var bmp = new Bitmap(900, 620)) { de.DrawToBitmap(bmp, new Rectangle(0, 0, 900, 620)); bmp.Save(Path.Combine(dir, "m11-data-ui.png")); }

            // 4. 出版物元素、图片、渲染
            var pub = PubDocument.CreateBlank();
            pub.Title = "产品单页";
            var page = pub.Pages[0];
            page.Elements.Add(new PubElement { Kind = 1, X = 64, Y = 260, W = 300, H = 120, FillArgb = unchecked((int)0xFFFFE8CC), LineArgb = unchecked((int)0xFFFF7A00) });
            page.Elements.Add(new PubElement { Kind = 0, X = 80, Y = 280, W = 260, H = 80, Text = "形状上的文字", FontSize = 22f, Bold = true, ColorArgb = unchecked((int)0xFF7A3E00) });
            page.Elements.Add(new PubElement { Kind = 0, X = 64, Y = 420, W = 666, H = 60, Text = "NOVA Publisher 实际排版画布", FontSize = 28f });
            string nvpub = Path.Combine(dir, "m11-pub.nvpub");
            PubDocument.Save(pub, nvpub);
            var pub2 = PubDocument.Load(nvpub);
            Check(pub2.Pages.Count == 1 && pub2.Pages[0].Elements.Count == 6, "PUB_MODEL", pub2.Pages[0].Elements.Count.ToString());
            using (var bmp = PubRenderer.RenderPage(pub2.Pages[0], 1f))
            {
                Check(bmp.Width == 794 && bmp.Height == 1123, "PUB_RENDER_SIZE", bmp.Width + "x" + bmp.Height);
                bmp.Save(Path.Combine(dir, "m11-pub-page.png"));
            }
            var pe = new PubEditor();
            pe.Size = new Size(900, 620);
            pe.LoadFile(nvpub);
            Check(pe.StatusInfo.Contains("第 1 页") && pe.StatusInfo.Contains("6 个对象"), "PUB_EDITOR_LOAD", pe.StatusInfo);
            string nvpub2 = Path.Combine(dir, "m11-pub-resaved.nvpub");
            pe.SaveTo(nvpub2);
            Check(PubDocument.Load(nvpub2).Pages[0].Elements.Count == 6, "PUB_EDITOR_RESAVE", nvpub2);
            pe.CreateControl();
            using (var bmp = new Bitmap(900, 620)) { pe.DrawToBitmap(bmp, new Rectangle(0, 0, 900, 620)); bmp.Save(Path.Combine(dir, "m11-pub-ui.png")); }
            var rendered = pe.RenderPages(1.2f);
            Check(rendered.Count == 1, "PUB_PRINT_RENDER", rendered.Count.ToString());
            foreach (var b in rendered) b.Dispose();

            // 5. 图片对象
            var img = new Bitmap(60, 40);
            using (var g = Graphics.FromImage(img)) { g.Clear(Color.SteelBlue); g.DrawString("NOVA", SystemFonts.DefaultFont, Brushes.White, 4, 10); }
            string ip = Path.Combine(dir, "m11-icon.png"); img.Save(ip);
            byte[] bytes = File.ReadAllBytes(ip);
            var ie = new PubElement { Kind = 2, X = 430, Y = 280, W = 180, H = 120, ImageBase64 = Convert.ToBase64String(bytes), Image = Image.FromStream(new MemoryStream(bytes)) };
            page.Elements.Add(ie);
            PubDocument.Save(pub, nvpub);
            var withImg = PubDocument.Load(nvpub);
            Check(withImg.Pages[0].Elements[withImg.Pages[0].Elements.Count - 1].Image != null, "PUB_IMAGE", "ok");
            // 6. Word 内嵌图片
            var imgDoc = new DocEditor();
            imgDoc.InsertImage(File.ReadAllBytes(ip), 60, 40, "png");
            string imgDocx = Path.Combine(dir, "m11-doc-image.docx");
            NovaOffice.Doc.DocxIO.Save(imgDoc.Model, imgDocx);
            var imgLoaded = NovaOffice.Doc.DocxIO.Load(imgDocx);
            bool hasImg = false;
            foreach (var p in imgLoaded.Paras) if (p.Image != null) { hasImg = true; break; }
            Check(hasImg, "DOC_IMAGE_LOAD", imgLoaded.Paras.Count.ToString());
            if (hasImg)
            {
                var pages = NovaOffice.Doc.DocPrinter.RenderPages(imgLoaded, 1f);
                Check(pages.Count > 0, "DOC_IMAGE_RENDER", pages.Count.ToString());
                foreach (var b in pages) b.Dispose();
            }
            imgDoc.CreateControl();
            imgDoc.Size = new Size(900, 620);
            using (var bmp = new Bitmap(900, 620)) { imgDoc.DrawToBitmap(bmp, new Rectangle(0, 0, 900, 620)); bmp.Save(Path.Combine(dir, "m11-doc-image-ui.png")); }

            // 7. Excel 单元格批注
            var wb = Workbook.CreateEmpty();
            wb.Current.SetRaw(0, 0, "带批注的单元格");
            wb.Current.Comments.Add(new SheetComment { R = 0, C = 0, Text = "请复核这个数字", Author = "质检员" });
            string cmx = Path.Combine(dir, "m11-comment.xlsx");
            XlsxIO.Save(wb, cmx);
            var wb2 = XlsxIO.Load(cmx);
            Check(wb2.Current.Comments.Count == 1 && wb2.Current.Comments[0].Text == "请复核这个数字", "XLSX_COMMENT", wb2.Current.Comments.Count.ToString());
            Check(wb2.Current.Comments[0].Author == "质检员", "XLSX_COMMENT_AUTHOR", wb2.Current.Comments[0].Author);

            img.Dispose();
        }
        catch (Exception ex)
        {
            _fail++;
            Console.WriteLine("EXCEPTION " + ex);
        }
        Console.WriteLine("M11 RESULT " + (_fail == 0 ? "ALL PASS" : _fail + " FAIL"));
        Environment.Exit(_fail == 0 ? 0 : 1);
    }
}






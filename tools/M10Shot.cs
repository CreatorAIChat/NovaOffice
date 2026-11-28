using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using NovaOffice.Doc;

internal static class M10Shot
{
    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        string tmp = "E:\\NovaOffice\\docs\\m9-probe\\m10-comment-view.docx";
        var model = DocModel.CreateBlank();
        model.Paras[0].Runs[0].Text = "NOVA OFFICE 批注演示：本段文字用于验证批注锚定、浅黄色段落标记以及 DOCX comments.xml 往返。";
        var p2 = new DPara();
        p2.Runs.Add(new DRun { Text = "第二段保持普通样式，用于对比批注高亮效果。" });
        model.Paras.Add(p2);
        DocxIO.Save(model, tmp);

        var form = new Form { ClientSize = new Size(920, 1000), ShowInTaskbar = false };
        form.StartPosition = FormStartPosition.Manual;
        form.Location = new Point(-4000, 0);
        var doc = new DocEditor { Dock = DockStyle.Fill };
        doc.LoadFile(tmp);
        doc.AddComment("请核对本段数据来源，并在发布前更新图表。");
        doc.ZoomOut();
        form.Controls.Add(doc);
        form.Show();
        Application.DoEvents();
        doc.Refresh();
        Application.DoEvents();

        using (var bmp = new Bitmap(form.ClientSize.Width, form.ClientSize.Height))
        {
            doc.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
            bmp.Save("E:\\NovaOffice\\docs\\m9-doc-comments.png", System.Drawing.Imaging.ImageFormat.Png);
        }
        form.Dispose();
        Console.WriteLine("OK m9-doc-comments.png");
    }
}

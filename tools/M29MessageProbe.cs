using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.UI;

public static class M29MessageProbe
{
    private static int _fail;
    private static string _dir;

    private static void Check(bool ok, string name, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail == null ? "" : "  [" + detail + "]"));
        if (!ok) _fail++;
    }

    private static Button Primary(Control parent)
    {
        foreach (Control c in parent.Controls)
        {
            if (c is Button && c.BackColor == Theme.Accent) return (Button)c;
            var b = Primary(c);
            if (b != null) return b;
        }
        return null;
    }

    private static Button CloseOf(Form f)
    {
        foreach (Control c in f.Controls) if (c is Button && ((Button)c).Text == "×") return (Button)c;
        return null;
    }

    private static void Test(string name, string text, string title, MessageBoxButtons buttons, MessageBoxIcon icon)
    {
        var f = NovaMessageBox.Create(text, title, buttons, icon);
        Check(f is NovaDialogForm, name + " themed chrome", f.Width + "x" + f.Height);
        Check(f.FormBorderStyle == FormBorderStyle.None, name + " borderless", null);
        Check(CloseOf(f) != null, name + " close button", null);
        var primary = Primary(f.Content);
        Check(primary != null && primary.Text.Length > 0, name + " primary action", primary == null ? "none" : primary.Text);
        if (buttons == MessageBoxButtons.YesNo)
            Check(primary != null && primary.Text == "是", name + " yes primary", primary == null ? "none" : primary.Text);

        f.Show();
        Application.DoEvents();
        Button firstButton = null;
        Label firstLabel = null;
        foreach (Control c in f.Content.Controls)
        {
            if (firstButton == null && c is Button) firstButton = (Button)c;
            if (firstLabel == null && c is Label) firstLabel = (Label)c;
        }
        if (firstLabel != null && firstButton != null)
            Check(firstLabel.Bottom <= firstButton.Top - 6, name + " text/button no overlap",
                firstLabel.Bottom + "/" + firstButton.Top);

        using (var bmp = new Bitmap(f.Width, f.Height))
        {
            f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
            bmp.Save(Path.Combine(_dir, name + ".png"), System.Drawing.Imaging.ImageFormat.Png);
        }
        f.Close();
    }

    private static DialogResult ClickAndGet(MessageBoxButtons buttons, MessageBoxIcon icon, string buttonText)
    {
        var timer = new Timer { Interval = 120 };
        int tries = 0;
        timer.Tick += delegate
        {
            tries++;
            var f = Form.ActiveForm;
            if (f is NovaDialogForm)
            {
                foreach (Control c in ((NovaDialogForm)f).Content.Controls)
                {
                    if (c is Button && ((Button)c).Text == buttonText)
                    {
                        timer.Stop();
                        ((Button)c).PerformClick();
                        return;
                    }
                }
            }
            if (tries > 20) timer.Stop();
        };
        timer.Start();
        var result = NovaMessageBox.Show(null, "自动化交互测试。", "消息框交互", buttons, icon);
        timer.Stop();
        return result;
    }

    public static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        _dir = args.Length > 0 ? args[0] : "docs\\m29-probe";
        Directory.CreateDirectory(_dir);

        Test("m29-info", "已注册桌面右键「新建」：文字文档 / 电子表格 / 演示文稿。", "NOVA OFFICE",
            MessageBoxButtons.OK, MessageBoxIcon.Information);
        Test("m29-warning", "当前图片数据无法解码，请确认图片完整后重试。", "图片效果",
            MessageBoxButtons.OK, MessageBoxIcon.Warning);
        Test("m29-confirm", "「季度报告」有未保存的修改。\n\n是否保存？", "NOVA OFFICE",
            MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        Test("m29-error", "无法打开文件：系统找不到指定的路径。请检查文件是否已被移动、重命名或删除，并确认当前账户拥有该目录的读取权限；如果文件位于网络共享或同步盘中，请等待同步完成后再试。路径：C:\\Users\\Administrator\\Documents\\季度经营分析与预算复盘\\2026 年第四季度\\NOVA 项目交付与验收材料\\最终版\\季度报告.docx",
            "打开文件", MessageBoxButtons.OK, MessageBoxIcon.Error);

        Check(ClickAndGet(MessageBoxButtons.OK, MessageBoxIcon.Information, "确定") == DialogResult.OK,
            "m29 modal OK result", null);
        Check(ClickAndGet(MessageBoxButtons.YesNo, MessageBoxIcon.Question, "是") == DialogResult.Yes,
            "m29 modal Yes result", null);

        Console.WriteLine(_fail == 0 ? "ALL PASS" : ("FAILURES " + _fail));
        return _fail == 0 ? 0 : 2;
    }
}

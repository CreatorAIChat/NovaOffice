using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;
using NovaOffice.UI;

namespace NovaOffice.Mail
{
    /// <summary>SMTP 发送设置；配置保存在用户目录，下一次发送自动带出。</summary>
    public class SmtpForm : NovaDialogForm
    {
        private readonly TextBox _host;
        private readonly TextBox _port;
        private readonly TextBox _user;
        private readonly TextBox _pass;
        private readonly CheckBox _ssl;

        public string Host { get { return _host.Text.Trim(); } }
        public int Port { get { return int.Parse(_port.Text.Trim()); } }
        public string User { get { return _user.Text.Trim(); } }
        public string Password { get { return _pass.Text; } }
        public bool Ssl { get { return _ssl.Checked; } }

        public SmtpForm(MailDoc doc)
            : base("发送邮件 · SMTP 设置", new Size(440, 350))
        {
            Text = "发送邮件 · SMTP 设置";
            
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            var cfg = Load();
            _host = Row("SMTP 服务器", 38, cfg.Length > 0 ? cfg[0] : "");
            _port = Row("端口", 100, cfg.Length > 1 ? cfg[1] : "465");
            _ssl = new CheckBox { Text = "使用 SSL / TLS", Location = new Point(24, 138), Size = new Size(180, 22), Checked = cfg.Length < 4 || cfg[3] != "0" };
            Body.Controls.Add(_ssl);
            _user = Row("账号", 188, cfg.Length > 2 ? cfg[2] : (doc != null ? doc.From : ""));
            _pass = Row("密码 / 授权码", 248, cfg.Length > 4 ? cfg[4] : "");
            _pass.UseSystemPasswordChar = true;

            var tip = new Label
            {
                Text = "示例：smtp.qq.com / 465；企业邮箱请填写管理员提供的服务器。",
                Location = new Point(24, 282),
                Size = new Size(390, 20),
                ForeColor = Theme.Muted,
                Font = UiScale.UiFont(8f)
            };
            Body.Controls.Add(tip);

            var ok = new Button { Text = "发送", Location = new Point(238, 312), Size = new Size(88, 30), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(330, 312), Size = new Size(84, 30), DialogResult = DialogResult.Cancel };
            ok.Click += (s, e) =>
            {
                int p;
                if (Host.Length == 0 || !int.TryParse(_port.Text.Trim(), out p) || p <= 0)
                {
                    MessageBox.Show(this, "请填写有效的 SMTP 服务器和端口。", "邮件", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DialogResult = DialogResult.None;
                    return;
                }
                Save();
            };
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
        }

        private TextBox Row(string label, int y, string value)
        {
            Body.Controls.Add(new Label { Text = label, Location = new Point(24, y - 20), Size = new Size(390, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.3f) });
            var box = new TextBox { Location = new Point(24, y), Size = new Size(390, 24), Text = value, BorderStyle = BorderStyle.FixedSingle };
            Body.Controls.Add(box);
            return box;
        }

        private static string ConfigPath()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NovaOffice");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "smtp.ini");
        }

        private static string[] Load()
        {
            try
            {
                if (!File.Exists(ConfigPath())) return new string[0];
                return File.ReadAllLines(ConfigPath());
            }
            catch { return new string[0]; }
        }

        private void Save()
        {
            try
            {
                File.WriteAllLines(ConfigPath(), new string[]
                {
                    Host, _port.Text.Trim(), User, Ssl ? "1" : "0", Password
                });
            }
            catch { }
        }
    }
}



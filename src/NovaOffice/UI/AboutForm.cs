using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>
    /// 关于详情页：产品信息、MIT 许可、技术栈、第三方资源说明和即时语言切换。
    /// 纯 GDI+ 绘制；许可证正文使用只读 LicenseView 以便滚动与复制。
    /// </summary>
    public class AboutForm : Form
    {
        private readonly LangChip _chip;
        private readonly LicenseView _license;
        private readonly Timer _noticeTimer;
        private string _tab = "overview";
        private string _notice = "";
        private Rectangle _closeRect;
        private Rectangle[] _tabRects = new Rectangle[4];
        private Rectangle _copyRect, _licenseBtnRect, _githubRect, _closeBtnRect;
        private Rectangle _contentRect;
        private int _hover = -1;

        public AboutForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            DoubleBuffered = true;
            KeyPreview = true;
            BackColor = Theme.Paper;
            Font = UiScale.UiFont(9f);
            Text = Lang.S("关于") + " " + AppInfo.Product;

            Width = UiScale.I(920);
            Height = UiScale.I(650);
            var wa = Screen.PrimaryScreen.WorkingArea;
            Width = Math.Min(Width, wa.Width - UiScale.I(24));
            Height = Math.Min(Height, wa.Height - UiScale.I(28));
            MinimumSize = new Size(Math.Min(760, Width), Math.Min(520, Height));

            _chip = new LangChip();
            _chip.Picked += code => Lang.Set(code);
            Controls.Add(_chip);

            _license = new LicenseView
            {
                BackColor = Color.White,
                ForeColor = Theme.Text,
                Font = UiScale.UiFont(8.6f),
                Content = AppInfo.LicenseText,
                Visible = false
            };
            Controls.Add(_license);

            _noticeTimer = new Timer { Interval = 3500 };
            _noticeTimer.Tick += delegate { _noticeTimer.Stop(); _notice = ""; Invalidate(); };

            Lang.Changed += OnLanguageChanged;
            Resize += delegate { LayoutUI(); Invalidate(); };
            LayoutUI();
        }

        private void OnLanguageChanged()
        {
            try
            {
                Text = Lang.S("关于") + " " + AppInfo.Product;
                _chip.Sync();
                Invalidate();
            }
            catch { }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (Owner != null)
                Location = new Point(Owner.Left + (Owner.Width - Width) / 2,
                    Owner.Top + Math.Max(10, (Owner.Height - Height) / 2));
            LayoutUI();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            Lang.Changed -= OnLanguageChanged;
            _noticeTimer.Stop();
            base.OnFormClosed(e);
        }

        private void LayoutUI()
        {
            if (_chip == null || _license == null) return;
            int top = UiScale.I(142);
            int bottom = Height - UiScale.I(62);
            _contentRect = new Rectangle(UiScale.I(32), top, Width - UiScale.I(64), bottom - top);
            _closeRect = new Rectangle(Width - UiScale.I(50), 0, UiScale.I(50), UiScale.I(62));
            _chip.SetBounds(Width - UiScale.I(238), UiScale.I(22), UiScale.I(184), UiScale.I(34));

            int tabX = UiScale.I(40);
            for (int i = 0; i < 4; i++)
            {
                _tabRects[i] = new Rectangle(tabX, UiScale.I(94), UiScale.I(142), UiScale.I(38));
                tabX += UiScale.I(148);
            }

            int footerY = Height - UiScale.I(50);
            _closeBtnRect = new Rectangle(Width - UiScale.I(126), footerY, UiScale.I(96), UiScale.I(30));
            _githubRect = new Rectangle(Width - UiScale.I(268), footerY, UiScale.I(132), UiScale.I(30));
            _licenseBtnRect = new Rectangle(Width - UiScale.I(408), footerY, UiScale.I(132), UiScale.I(30));
            _copyRect = new Rectangle(Width - UiScale.I(540), footerY, UiScale.I(124), UiScale.I(30));

            _license.SetBounds(_contentRect.X, _contentRect.Y + UiScale.I(94),
                _contentRect.Width, _contentRect.Height - UiScale.I(104));
            _license.Font = UiScale.UiFont(8.6f);
            _license.Content = AppInfo.LicenseText;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Theme.Paper);

            // 顶部黑色品牌栏
            using (var b = new SolidBrush(Theme.Ink)) g.FillRectangle(b, 0, 0, Width, UiScale.I(62));
            using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, UiScale.I(24), UiScale.I(16), UiScale.I(4), UiScale.I(30));
            Theme.UiText(g, AppInfo.Product, UiScale.UiFont(17f, FontStyle.Bold), Color.White,
                new Rectangle(UiScale.I(40), UiScale.I(7), UiScale.I(260), UiScale.I(30)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "v" + AppInfo.Version + "  ·  " + AppInfo.License + " OPEN SOURCE", UiScale.NumFont(8f),
                Color.FromArgb(120, 130, 144),
                new Rectangle(UiScale.I(42), UiScale.I(32), UiScale.I(320), UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            Theme.UiText(g, Lang.S("界面语言"), UiScale.UiFont(8f), Color.FromArgb(155, 164, 176),
                new Rectangle(_chip.Left - UiScale.I(96), UiScale.I(20), UiScale.I(90), UiScale.I(38)),
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            if (_hover == 90)
                using (var b = new SolidBrush(Theme.Warn)) g.FillRectangle(b, _closeRect);
            using (var p = new Pen(Color.White, 1.2f))
            {
                float cx = _closeRect.X + _closeRect.Width / 2f, cy = _closeRect.Y + _closeRect.Height / 2f;
                float d = UiScale.F(6);
                g.DrawLine(p, cx - d, cy - d, cx + d, cy + d);
                g.DrawLine(p, cx + d, cy - d, cx - d, cy + d);
            }

            // 标签
            string[] tabs = { "关于", "开源许可", "技术细节", "第三方组件" };
            string[] keys = { "overview", "license", "tech", "third" };
            for (int i = 0; i < 4; i++)
            {
                var r = _tabRects[i];
                bool on = _tab == keys[i];
                bool hot = _hover == i;
                if (on || hot)
                    Theme.FillRound(g, new RectangleF(r.X, r.Y + UiScale.I(4), r.Width, r.Height - UiScale.I(8)),
                        UiScale.I(6), on ? Theme.AccentSoft : Theme.Hover);
                Theme.UiText(g, Lang.S(tabs[i]), UiScale.UiFont(9.5f, on ? FontStyle.Bold : FontStyle.Regular),
                    on ? Theme.AccentDark : (hot ? Theme.Text : Theme.Muted), r,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                if (on)
                    using (var b = new SolidBrush(Theme.Accent))
                        g.FillRectangle(b, r.X + UiScale.I(20), r.Bottom - UiScale.I(5), r.Width - UiScale.I(40), UiScale.I(2));
            }

            if (_tab == "overview") DrawOverview(g);
            else if (_tab == "license") DrawLicenseHeader(g);
            else if (_tab == "tech") DrawTech(g);
            else DrawThirdParty(g);

            // 页脚
            using (var p = new Pen(Theme.Line)) g.DrawLine(p, 0, Height - UiScale.I(62), Width, Height - UiScale.I(62));
            Theme.UiText(g, AppInfo.Product + " · " + Lang.S("版本") + " " + AppInfo.Version + " · " + Lang.S("代码许可证") + " " + AppInfo.License,
                UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(UiScale.I(32), Height - UiScale.I(58), Width - UiScale.I(580), UiScale.I(46)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            DrawButton(g, _copyRect, Lang.S("复制 MIT 许可"), _hover == 30, false);
            DrawButton(g, _licenseBtnRect, Lang.S("打开 LICENSE"), _hover == 31, false);
            DrawButton(g, _githubRect, Lang.S("打开 GitHub"), _hover == 32, false);
            DrawButton(g, _closeBtnRect, Lang.S("关闭"), _hover == 33, true);

            if (!string.IsNullOrEmpty(_notice))
                Theme.UiText(g, _notice, UiScale.UiFont(8f), Theme.AccentDark,
                    new Rectangle(UiScale.I(32), Height - UiScale.I(96), Width - UiScale.I(580), UiScale.I(22)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        private void DrawOverview(Graphics g)
        {
            var brand = new Rectangle(_contentRect.X, _contentRect.Y + UiScale.I(10), UiScale.I(310), _contentRect.Height - UiScale.I(16));
            Theme.FillRound(g, brand, UiScale.I(12), Theme.Ink);
            using (var p = new Pen(Color.FromArgb(34, 38, 46)))
            {
                for (int yy = brand.Y + UiScale.I(30); yy < brand.Bottom - UiScale.I(20); yy += UiScale.I(34))
                    g.DrawLine(p, brand.X + UiScale.I(18), yy, brand.Right - UiScale.I(18), yy);
            }
            Theme.UiText(g, "NOVA", UiScale.NumFont(25f, FontStyle.Bold), Color.White,
                new Rectangle(brand.X + UiScale.I(26), brand.Y + UiScale.I(26), brand.Width - UiScale.I(52), UiScale.I(40)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "OFFICE", UiScale.NumFont(16f, FontStyle.Bold), Theme.Accent,
                new Rectangle(brand.X + UiScale.I(26), brand.Y + UiScale.I(60), brand.Width - UiScale.I(52), UiScale.I(30)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("桌面办公套件 · 手绘界面"), UiScale.UiFont(9f),
                Color.FromArgb(174, 182, 194),
                new Rectangle(brand.X + UiScale.I(26), brand.Y + UiScale.I(100), brand.Width - UiScale.I(52), UiScale.I(44)),
                TextFormatFlags.Left | TextFormatFlags.WordBreak);
            Theme.UiText(g, "v" + AppInfo.Version, UiScale.NumFont(10f), Theme.Accent,
                new Rectangle(brand.X + UiScale.I(26), brand.Bottom - UiScale.I(64), brand.Width - UiScale.I(52), UiScale.I(24)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "MIT OPEN SOURCE", UiScale.NumFont(7.5f), Color.FromArgb(120, 130, 144),
                new Rectangle(brand.X + UiScale.I(26), brand.Bottom - UiScale.I(40), brand.Width - UiScale.I(52), UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            int x = brand.Right + UiScale.I(28);
            int w = Width - x - UiScale.I(38);
            int y = _contentRect.Y + UiScale.I(8);
            Theme.UiText(g, Lang.S("关于"), UiScale.UiFont(14f, FontStyle.Bold), Theme.Text,
                new Rectangle(x, y, w, UiScale.I(30)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "NOVA OFFICE · " + Lang.S("版本") + " " + AppInfo.Version + " · " + AppInfo.License,
                UiScale.UiFont(8.5f), Theme.Muted,
                new Rectangle(x, y + UiScale.I(28), w, UiScale.I(22)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            int rowY = y + UiScale.I(62);
            int rowH = Math.Max(UiScale.I(30), Math.Min(UiScale.I(38), (_contentRect.Bottom - rowY - UiScale.I(14)) / 8));
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("产品"), AppInfo.Product + " · " + AppInfo.Version);
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("运行时"), ".NET Framework 4.8 · Windows · " + AppInfo.ProcessArchitecture);
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("界面"), "GDI+ / WinForms · " + Lang.S("GDI+ 全自绘 UI"));
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("文档格式"), "DOCX / DOC / RTF · XLSX / XLS / CSV · PPTX / PPT");
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("代码许可证"), "MIT · " + AppInfo.Copyright);
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("仓库"), AppInfo.RepositoryUrl);
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("维护者"), AppInfo.Maintainer);
            DrawInfo(g, x, ref rowY, w, rowH, Lang.S("构建"), "MSBuild / csc.exe · NuGet: 0");

            Theme.UiText(g, Lang.S("源码以 MIT 许可证发布；模板和第三方资源不适用 MIT。"),
                UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(x, _contentRect.Bottom - UiScale.I(30), w, UiScale.I(26)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        private void DrawInfo(Graphics g, int x, ref int y, int w, int h, string label, string value)
        {
            using (var b = new SolidBrush(Color.FromArgb(249, 250, 252)))
                Theme.FillRound(g, new RectangleF(x, y, w, h - UiScale.I(4)), UiScale.I(6), Color.FromArgb(249, 250, 252));
            Theme.UiText(g, label, UiScale.UiFont(7.8f, FontStyle.Bold), Theme.Muted,
                new Rectangle(x + UiScale.I(12), y, UiScale.I(112), h - UiScale.I(4)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Theme.Ellipsis(g, value, UiScale.UiFont(8.8f), w - UiScale.I(138)), UiScale.UiFont(8.8f), Theme.Text,
                new Rectangle(x + UiScale.I(126), y, w - UiScale.I(138), h - UiScale.I(4)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            y += h;
        }

        private void DrawLicenseHeader(Graphics g)
        {
            int x = _contentRect.X;
            int y = _contentRect.Y;
            int w = _contentRect.Width;
            Theme.UiText(g, Lang.S("开源许可"), UiScale.UiFont(14f, FontStyle.Bold), Theme.Text,
                new Rectangle(x, y, w, UiScale.I(30)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.FillRound(g, new RectangleF(x, y + UiScale.I(38), UiScale.I(92), UiScale.I(24)),
                UiScale.I(5), Theme.AccentSoft);
            Theme.UiText(g, "MIT", UiScale.NumFont(9f, FontStyle.Bold), Theme.AccentDark,
                new Rectangle(x, y + UiScale.I(38), UiScale.I(92), UiScale.I(24)),
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("源码以 MIT 许可证发布；模板和第三方资源不适用 MIT。"),
                UiScale.UiFont(8.5f), Theme.Muted,
                new Rectangle(x + UiScale.I(106), y + UiScale.I(34), w - UiScale.I(106), UiScale.I(30)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            using (var p = new Pen(Theme.Line)) g.DrawLine(p, x, y + UiScale.I(74), x + w, y + UiScale.I(74));
            _license.Visible = true;
        }

        private void DrawTech(Graphics g)
        {
            int x = _contentRect.X, y = _contentRect.Y, w = _contentRect.Width;
            Theme.UiText(g, Lang.S("技术细节"), UiScale.UiFont(14f, FontStyle.Bold), Theme.Text,
                new Rectangle(x, y, w, UiScale.I(30)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, AppInfo.Tagline, UiScale.UiFont(8.5f), Theme.Muted,
                new Rectangle(x, y + UiScale.I(28), w, UiScale.I(22)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            int gap = UiScale.I(14);
            int cardW = (w - gap) / 2;
            int cardH = Math.Max(UiScale.I(118), (_contentRect.Height - UiScale.I(76)) / 2);
            int top = y + UiScale.I(64);
            DrawCard(g, new Rectangle(x, top, cardW, cardH), Lang.S("运行时"),
                new string[] { ".NET Framework 4.8", "C# · WinForms", AppInfo.ProcessArchitecture + " · Windows 7+", "x86 / x64" });
            DrawCard(g, new Rectangle(x + cardW + gap, top, cardW, cardH), Lang.S("界面"),
                new string[] { "GDI+ " + Lang.S("GDI+ 全自绘 UI"), Lang.S("无第三方 UI 库"), Lang.S("原生 TextBox 输入桥接"), Lang.S("90%–150% 界面缩放") });
            DrawCard(g, new Rectangle(x, top + cardH + gap, cardW, cardH), Lang.S("文档格式"),
                new string[] { "DOCX / DOC / RTF", "XLSX / XLS / CSV / TSV", "PPTX / PPT / NVPPT", Lang.S("内置 OOXML 读写器") });
            DrawCard(g, new Rectangle(x + cardW + gap, top + cardH + gap, cardW, cardH), Lang.S("构建"),
                new string[] { "NovaOffice.sln", "MSBuild Release", Lang.S("csc.exe 验证探针"), Lang.S("NuGet 依赖: 0") });
        }

        private void DrawCard(Graphics g, Rectangle r, string title, string[] lines)
        {
            Theme.FillRound(g, r, UiScale.I(9), Color.White);
            Theme.DrawRound(g, r, UiScale.I(9), Theme.Line, 1);
            Theme.UiText(g, title, UiScale.UiFont(9.5f, FontStyle.Bold), Theme.Text,
                new Rectangle(r.X + UiScale.I(16), r.Y + UiScale.I(12), r.Width - UiScale.I(32), UiScale.I(22)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            using (var b = new SolidBrush(Theme.Accent))
                g.FillRectangle(b, r.X + UiScale.I(16), r.Y + UiScale.I(38), UiScale.I(24), UiScale.I(2));
            int yy = r.Y + UiScale.I(48);
            foreach (string line in lines)
            {
                Theme.UiText(g, "· " + line, UiScale.UiFont(8f), Theme.Muted,
                    new Rectangle(r.X + UiScale.I(18), yy, r.Width - UiScale.I(36), UiScale.I(20)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                yy += UiScale.I(21);
            }
        }

        private void DrawThirdParty(Graphics g)
        {
            int x = _contentRect.X, y = _contentRect.Y, w = _contentRect.Width;
            Theme.UiText(g, Lang.S("第三方组件"), UiScale.UiFont(14f, FontStyle.Bold), Theme.Text,
                new Rectangle(x, y, w, UiScale.I(30)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "MIT covers the NOVA OFFICE source code only. Templates and third-party assets keep their own licenses.",
                UiScale.UiFont(8.5f), Theme.Muted,
                new Rectangle(x, y + UiScale.I(28), w, UiScale.I(22)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            int top = y + UiScale.I(64);
            DrawNotice(g, new Rectangle(x, top, w, UiScale.I(78)),
                "ppttemplate.ai", "CC BY 4.0 · Templates by ppttemplate.ai (CC BY 4.0) · metadata and download links only; templates are not bundled.");
            DrawNotice(g, new Rectangle(x, top + UiScale.I(88), w, UiScale.I(78)),
                "Vertex42", "Private Use · 6 XLSX + 4 DOCX direct links; template files are not redistributed in this repository.");
            DrawNotice(g, new Rectangle(x, top + UiScale.I(176), w, UiScale.I(78)),
                "PresentationGO / domestic sites", "Free/commercial terms vary; NOVA opens the source site and never bypasses login, WAF or download restrictions.");
            DrawNotice(g, new Rectangle(x, top + UiScale.I(264), w, UiScale.I(78)),
                ".NET Framework / Windows", "System assemblies and Windows APIs only. No Office, WPS, COM or third-party UI library.");
        }

        private void DrawNotice(Graphics g, Rectangle r, string title, string text)
        {
            Theme.FillRound(g, r, UiScale.I(8), Color.White);
            Theme.DrawRound(g, r, UiScale.I(8), Theme.Line, 1);
            Theme.UiText(g, title, UiScale.UiFont(9f, FontStyle.Bold), Theme.Text,
                new Rectangle(r.X + UiScale.I(16), r.Y + UiScale.I(9), r.Width - UiScale.I(32), UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, text, UiScale.UiFont(7.8f), Theme.Muted,
                new Rectangle(r.X + UiScale.I(16), r.Y + UiScale.I(29), r.Width - UiScale.I(32), r.Height - UiScale.I(36)),
                TextFormatFlags.Left | TextFormatFlags.WordBreak);
        }

        private void DrawButton(Graphics g, Rectangle r, string text, bool hot, bool primary)
        {
            if (primary)
                Theme.FillRound(g, r, UiScale.I(6), hot ? Theme.Accent : Theme.Ink);
            else
                Theme.FillRound(g, r, UiScale.I(6), hot ? Theme.Hover : Color.White);
            if (!primary) Theme.DrawRound(g, r, UiScale.I(6), Theme.Line2, 1);
            Theme.UiText(g, text, UiScale.UiFont(8f, primary ? FontStyle.Bold : FontStyle.Regular),
                primary ? Color.White : Theme.Text, r,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int h = -1;
            if (_closeRect.Contains(e.Location)) h = 90;
            else if (_copyRect.Contains(e.Location)) h = 30;
            else if (_licenseBtnRect.Contains(e.Location)) h = 31;
            else if (_githubRect.Contains(e.Location)) h = 32;
            else if (_closeBtnRect.Contains(e.Location)) h = 33;
            else
            {
                for (int i = 0; i < 4; i++) if (_tabRects[i].Contains(e.Location)) h = i;
            }
            if (h != _hover)
            {
                _hover = h;
                Cursor = h >= 0 ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = -1;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            if (_closeRect.Contains(e.Location) || _closeBtnRect.Contains(e.Location)) { Close(); return; }

            for (int i = 0; i < 4; i++)
            {
                if (_tabRects[i].Contains(e.Location))
                {
                    string[] keys = { "overview", "license", "tech", "third" };
                    _tab = keys[i];
                    _license.Visible = _tab == "license";
                    if (_license.Visible) _license.Focus();
                    LayoutUI();
                    Invalidate();
                    return;
                }
            }

            if (_copyRect.Contains(e.Location))
            {
                try { Clipboard.SetText(AppInfo.LicenseText); _notice = Lang.S("复制的许可文本已放入剪贴板。"); _noticeTimer.Start(); }
                catch { }
                Invalidate();
                return;
            }
            if (_licenseBtnRect.Contains(e.Location)) { OpenLicense(); return; }
            if (_githubRect.Contains(e.Location)) { OpenGitHub(); return; }

            if (e.Y < UiScale.I(62))
            {
                ReleaseCapture();
                SendMessage(Handle, 0xA1, 0x2, 0);
            }
        }

        private void OpenLicense()
        {
            string path = AppInfo.LicensePath;
            if (string.IsNullOrEmpty(path))
            {
                MessageBox.Show(this, Lang.S("未找到 LICENSE 文件。"), AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); } catch { }
        }

        private void OpenGitHub()
        {
            if (AppInfo.RepositoryUrl.IndexOf("your-github-username", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                MessageBox.Show(this, Lang.S("GitHub 仓库尚未发布。发布前请在 AppInfo.cs 里替换仓库地址。"),
                    AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try { Process.Start(new ProcessStartInfo(AppInfo.RepositoryUrl) { UseShellExecute = true }); } catch { }
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

        /// <summary>带下拉菜单的语言切换胶囊。纯 GDI+ 绘制，菜单使用系统原生 ContextMenuStrip。</summary>
        private class LangChip : Control
        {
            public event Action<string> Picked;
            private ContextMenuStrip _menu;

            public LangChip()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                    ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                Cursor = Cursors.Hand;
            }

            public void Sync()
            {
                Invalidate();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Theme.Ink);
                var r = new RectangleF(0, 0, Width - 1, Height - 1);
                Theme.FillRound(g, r, UiScale.I(6), Color.FromArgb(27, 30, 36));
                Theme.DrawRound(g, r, UiScale.I(6), Color.FromArgb(56, 62, 74), 1);
                Theme.UiText(g, Lang.NativeName + "  ▾", UiScale.UiFont(8.5f, FontStyle.Bold), Color.White,
                    new Rectangle(UiScale.I(12), 0, Width - UiScale.I(24), Height),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            }

            protected override void OnMouseDown(MouseEventArgs e)
            {
                base.OnMouseDown(e);
                if (e.Button != MouseButtons.Left) return;
                if (_menu != null) { _menu.Dispose(); _menu = null; }
                _menu = new ContextMenuStrip();
                _menu.Font = UiScale.UiFont(9f);
                foreach (var l in Lang.Available)
                {
                    var item = new ToolStripMenuItem(l.Native) { Tag = l.Code, Checked = l.Code == Lang.Code };
                    item.Click += delegate(object s, EventArgs a)
                    {
                        var mi = s as ToolStripMenuItem;
                        if (mi != null && Picked != null) Picked((string)mi.Tag);
                    };
                    _menu.Items.Add(item);
                }
                _menu.Show(this, new Point(0, Height + 2));
            }
        }
    }
}



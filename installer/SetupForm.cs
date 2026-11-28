using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace NovaOfficeSetup
{
    /// <summary>NOVA 风格的轻量安装界面：纯 GDI+ 自绘，只有路径输入使用原生 TextBox。</summary>
    internal sealed class SetupForm : Form
    {
        private readonly TextBox _pathBox;
        private readonly float _scale;
        private readonly Font _brandFont;
        private readonly Font _brandSubFont;
        private readonly Font _titleFont;
        private readonly Font _subFont;
        private readonly Font _labelFont;
        private readonly Font _bodyFont;
        private readonly Font _smallFont;
        private readonly Font _buttonFont;
        private readonly Font _badgeFont;

        private Rectangle _closeRect;
        private Rectangle _browseRect;
        private Rectangle _installRect;
        private Rectangle _cancelRect;
        private Rectangle _desktopRect;
        private Rectangle _startRect;
        private Rectangle _shellRect;
        private Rectangle _langRect;

        private bool _desktop = true;
        private bool _start = true;
        private bool _shell = true;
        private bool _installing;
        private bool _done;
        private int _progress;
        private string _status = SetupLang.T("ready");
        private string _error;
        private readonly string _arch;

        public SetupForm()
        {
            _arch = Installer.AutoArchitecture;
            _scale = GetDpiScale();

            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = true;
            MaximizeBox = false;
            MinimizeBox = false;
            KeyPreview = true;
            DoubleBuffered = true;
            BackColor = Color.FromArgb(244, 247, 250);
            AutoScaleMode = AutoScaleMode.None;
            ClientSize = new Size(I(760), I(560));
            Text = SetupLang.T("appTitle");
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            string family = FontFamilyExists("Microsoft YaHei UI") ? "Microsoft YaHei UI" : "Segoe UI";
            _brandFont = new Font(family, 22f * _scale, FontStyle.Bold, GraphicsUnit.Pixel);
            _brandSubFont = new Font(family, 11f * _scale, FontStyle.Bold, GraphicsUnit.Pixel);
            _titleFont = new Font(family, 19f * _scale, FontStyle.Bold, GraphicsUnit.Pixel);
            _subFont = new Font(family, 10f * _scale, FontStyle.Regular, GraphicsUnit.Pixel);
            _labelFont = new Font(family, 10f * _scale, FontStyle.Bold, GraphicsUnit.Pixel);
            _bodyFont = new Font(family, 10f * _scale, FontStyle.Regular, GraphicsUnit.Pixel);
            _smallFont = new Font(family, 8.5f * _scale, FontStyle.Regular, GraphicsUnit.Pixel);
            _buttonFont = new Font(family, 10f * _scale, FontStyle.Bold, GraphicsUnit.Pixel);
            _badgeFont = new Font(family, 9f * _scale, FontStyle.Bold, GraphicsUnit.Pixel);

            _pathBox = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(38, 43, 52),
                Font = new Font(family, 10f * _scale, FontStyle.Regular, GraphicsUnit.Pixel),
                Text = Installer.DefaultInstallDirectory(_arch)
            };
            _pathBox.TextChanged += delegate { Invalidate(); };
            Controls.Add(_pathBox);

            LayoutControls();
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        private static float GetDpiScale()
        {
            try
            {
                using (var g = Graphics.FromHwnd(IntPtr.Zero))
                    return Math.Max(1f, g.DpiX / 96f);
            }
            catch { return 1f; }
        }

        private static bool FontFamilyExists(string name)
        {
            try
            {
                using (var f = new FontFamily(name)) return true;
            }
            catch { return false; }
        }

        private int I(float value)
        {
            return (int)Math.Round(value * _scale);
        }

        private void LayoutControls()
        {
            if (_pathBox == null) return;
            int w = ClientSize.Width;
            int h = ClientSize.Height;
            _closeRect = new Rectangle(w - I(54), 0, I(54), I(54));
            _langRect = new Rectangle(w - I(318), I(17), I(136), I(30));

            _pathBox.SetBounds(I(46), I(282), w - I(46) - I(40) - I(112), I(28));
            _browseRect = new Rectangle(w - I(40) - I(100), I(276), I(100), I(36));
            _installRect = new Rectangle(w - I(40) - I(160), h - I(60), I(160), I(42));
            _cancelRect = new Rectangle(_installRect.X - I(108), h - I(60), I(96), I(42));
            _desktopRect = new Rectangle(I(40), I(350), w - I(80), I(28));
            _startRect = new Rectangle(I(40), I(382), w - I(80), I(28));
            _shellRect = new Rectangle(I(40), I(414), w - I(80), I(28));
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutControls();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(Color.FromArgb(244, 247, 250));

            DrawHeader(g);
            DrawContent(g);
        }

        private void DrawHeader(Graphics g)
        {
            int w = ClientSize.Width;
            using (var b = new SolidBrush(Color.FromArgb(15, 18, 24)))
                g.FillRectangle(b, 0, 0, w, I(64));
            using (var b = new SolidBrush(Color.FromArgb(64, 210, 164)))
                g.FillRectangle(b, I(24), I(13), I(5), I(38));

            DrawText(g, "NOVA", _brandFont, Color.White, new Rectangle(I(40), I(7), I(130), I(32)));
            DrawText(g, "OFFICE", _brandSubFont, Color.FromArgb(64, 210, 164), new Rectangle(I(41), I(35), I(130), I(22)));
            DrawText(g, "SETUP · x86 / x64", _smallFont, Color.FromArgb(142, 154, 168),
                new Rectangle(I(168), I(24), I(220), I(20)));
            DrawText(g, "v" + SetupInfo.Version, _smallFont, Color.FromArgb(120, 132, 147),
                new Rectangle(w - I(156), I(24), I(96), I(20)), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            bool langHot = _langRect.Contains(PointToClient(Cursor.Position));
            using (var b = new SolidBrush(langHot ? Color.FromArgb(40, 47, 58) : Color.FromArgb(30, 35, 43)))
                g.FillRectangle(b, _langRect);
            using (var p = new Pen(langHot ? Color.FromArgb(90, 164, 140) : Color.FromArgb(52, 61, 74), 1f))
                g.DrawRectangle(p, _langRect);
            DrawText(g, SetupLang.NativeName(SetupLang.Code) + "  ▾", _smallFont,
                Color.FromArgb(196, 208, 220), _langRect,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);

            bool hot = _closeRect.Contains(PointToClient(Cursor.Position));
            if (hot)
            {
                using (var b = new SolidBrush(Color.FromArgb(42, 47, 57)))
                    g.FillRectangle(b, _closeRect);
            }
            using (var p = new Pen(Color.FromArgb(196, 204, 214), Math.Max(1f, 1.4f * _scale)))
            {
                int cx = _closeRect.X + _closeRect.Width / 2;
                int cy = _closeRect.Y + _closeRect.Height / 2;
                g.DrawLine(p, cx - I(6), cy - I(6), cx + I(6), cy + I(6));
                g.DrawLine(p, cx + I(6), cy - I(6), cx - I(6), cy + I(6));
            }
        }

        private void DrawContent(Graphics g)
        {
            int w = ClientSize.Width;
            int h = ClientSize.Height;

            if (_done)
            {
                DrawText(g, SetupLang.T("doneTitle"), _titleFont, Color.FromArgb(24, 28, 35), new Rectangle(I(40), I(88), w - I(80), I(34)));
                DrawText(g, SetupLang.T("doneSub"), _subFont, Color.FromArgb(106, 118, 132),
                    new Rectangle(I(40), I(124), w - I(80), I(22)));
                DrawArchCard(g, true);
                DrawText(g, _pathBox.Text.Trim(), _bodyFont, Color.FromArgb(38, 43, 52),
                    new Rectangle(I(46), I(276), w - I(86), I(30)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                DrawStatus(g);
                DrawButtons(g, SetupLang.T("launch"), SetupLang.T("close"));
                return;
            }

            DrawText(g, SetupLang.T("installTitle"), _titleFont, Color.FromArgb(24, 28, 35), new Rectangle(I(40), I(88), w - I(80), I(34)));
            DrawText(g, SetupLang.T("installSub"), _subFont,
                Color.FromArgb(106, 118, 132), new Rectangle(I(40), I(124), w - I(80), I(22)));
            DrawArchCard(g, false);

            DrawText(g, SetupLang.T("location"), _labelFont, Color.FromArgb(54, 62, 74), new Rectangle(I(40), I(252), I(180), I(22)));
            DrawPathBox(g);

            DrawText(g, SetupLang.T("options"), _labelFont, Color.FromArgb(54, 62, 74), new Rectangle(I(40), I(326), I(180), I(22)));
            DrawCheck(g, _desktopRect, _desktop, SetupLang.T("desktop"));
            DrawCheck(g, _startRect, _start, SetupLang.T("startmenu"));
            DrawCheck(g, _shellRect, _shell, SetupLang.T("shell"));

            DrawText(g, SetupLang.T("note"),
                _smallFont, Color.FromArgb(126, 137, 151), new Rectangle(I(40), I(448), w - I(80), I(20)));
            DrawStatus(g);
            DrawButtons(g, _error != null ? SetupLang.T("retry") : SetupLang.T("install"), SetupLang.T("cancel"));
        }

        private void DrawArchCard(Graphics g, bool done)
        {
            int w = ClientSize.Width;
            var card = new Rectangle(I(40), I(154), w - I(80), I(78));
            FillRound(g, card, I(12), Color.White);
            DrawRound(g, card, I(12), Color.FromArgb(224, 230, 237), 1);

            var icon = new Rectangle(card.X + I(18), card.Y + I(18), I(40), I(40));
            FillRound(g, icon, I(10), Color.FromArgb(225, 248, 239));
            DrawText(g, "N", _brandSubFont, Color.FromArgb(20, 146, 104),
                new Rectangle(icon.X, icon.Y + I(4), icon.Width, icon.Height - I(6)),
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);

            DrawText(g, SetupLang.T("arch"), _smallFont, Color.FromArgb(120, 132, 146),
                new Rectangle(card.X + I(74), card.Y + I(12), I(160), I(18)));
            DrawText(g, Installer.OsLabel + " · " + (Installer.Is64BitOs ? SetupLang.T("auto64") : SetupLang.T("auto32")),
                _bodyFont, Color.FromArgb(31, 37, 46), new Rectangle(card.X + I(74), card.Y + I(30), I(360), I(22)));
            DrawText(g, done ? SetupLang.T("archReady") : SetupLang.T("archHint"),
                _smallFont, Color.FromArgb(120, 132, 146), new Rectangle(card.X + I(74), card.Y + I(52), I(440), I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);

            string badge = done ? SetupLang.T("archDone") : Installer.ArchitectureLabel(_arch);
            var br = new Rectangle(card.Right - I(156), card.Y + I(25), I(136), I(30));
            FillRound(g, br, I(15), done ? Color.FromArgb(225, 248, 239) : Color.FromArgb(235, 247, 242));
            DrawText(g, badge, _badgeFont, Color.FromArgb(16, 132, 93), br,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private void DrawPathBox(Graphics g)
        {
            var r = new Rectangle(I(40), I(276), ClientSize.Width - I(40) - I(40) - I(112), I(36));
            FillRound(g, r, I(8), Color.White);
            DrawRound(g, r, I(8), _pathBox.Focused ? Color.FromArgb(64, 210, 164) : Color.FromArgb(218, 225, 233), 1);
            DrawButton(g, _browseRect, SetupLang.T("browse"), false, false);
        }

        private void DrawCheck(Graphics g, Rectangle row, bool check, string text)
        {
            var box = new Rectangle(row.X, row.Y + I(5), I(18), I(18));
            FillRound(g, box, I(4), check ? Color.FromArgb(64, 210, 164) : Color.White);
            DrawRound(g, box, I(4), check ? Color.FromArgb(64, 210, 164) : Color.FromArgb(190, 202, 214), 1);
            if (check)
            {
                using (var p = new Pen(Color.White, Math.Max(1.4f, 1.8f * _scale)))
                {
                    p.StartCap = LineCap.Round; p.EndCap = LineCap.Round;
                    g.DrawLine(p, box.X + I(4), box.Y + I(9), box.X + I(8), box.Y + I(13));
                    g.DrawLine(p, box.X + I(8), box.Y + I(13), box.X + I(14), box.Y + I(5));
                }
            }
            DrawText(g, text, _bodyFont, Color.FromArgb(48, 56, 67),
                new Rectangle(row.X + I(28), row.Y, row.Width - I(28), row.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        private void DrawStatus(Graphics g)
        {
            int w = ClientSize.Width;
            int h = ClientSize.Height;
            if (_error != null)
            {
                DrawText(g, _error, _smallFont, Color.FromArgb(192, 64, 64),
                    new Rectangle(I(40), h - I(96), w - I(80), I(20)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            }
            else
            {
                DrawText(g, _status, _smallFont, Color.FromArgb(102, 114, 128),
                    new Rectangle(I(40), h - I(96), w - I(80), I(20)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            }

            if (_installing || _done)
            {
                var bar = new Rectangle(I(40), h - I(72), w - I(80), I(5));
                FillRound(g, bar, I(3), Color.FromArgb(226, 232, 238));
                int pw = (int)Math.Round(bar.Width * Math.Max(0, Math.Min(100, _progress)) / 100.0);
                if (pw > 0) FillRound(g, new Rectangle(bar.X, bar.Y, pw, bar.Height), I(3), Color.FromArgb(64, 210, 164));
            }
        }

        private void DrawButtons(Graphics g, string primary, string secondary)
        {
            bool disabled = _installing;
            DrawButton(g, _cancelRect, secondary, false, disabled);
            DrawButton(g, _installRect, primary, true, disabled);
        }

        private void DrawButton(Graphics g, Rectangle r, string text, bool primary, bool disabled)
        {
            Color fill = primary ? Color.FromArgb(18, 154, 110) : Color.White;
            Color border = primary ? fill : Color.FromArgb(214, 221, 229);
            Color fg = primary ? Color.White : Color.FromArgb(48, 56, 67);
            if (disabled)
            {
                fill = primary ? Color.FromArgb(120, 196, 171) : Color.FromArgb(246, 248, 250);
                border = primary ? fill : Color.FromArgb(228, 233, 238);
                fg = primary ? Color.White : Color.FromArgb(150, 160, 172);
            }
            else if (r.Contains(PointToClient(Cursor.Position)))
            {
                fill = primary ? Color.FromArgb(11, 136, 96) : Color.FromArgb(245, 248, 251);
            }
            FillRound(g, r, I(8), fill);
            DrawRound(g, r, I(8), border, 1);
            DrawText(g, text, _buttonFont, fg, r,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        private static void FillRound(Graphics g, Rectangle r, int radius, Color color)
        {
            using (var path = RoundPath(r, radius))
            using (var b = new SolidBrush(color))
                g.FillPath(b, path);
        }

        private static void DrawRound(Graphics g, Rectangle r, int radius, Color color, float width)
        {
            using (var path = RoundPath(r, radius))
            using (var p = new Pen(color, Math.Max(1f, width)))
                g.DrawPath(p, path);
        }

        private static GraphicsPath RoundPath(Rectangle r, int radius)
        {
            int d = Math.Max(1, Math.Min(radius * 2, Math.Min(r.Width, r.Height)));
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void DrawText(Graphics g, string text, Font font, Color color, Rectangle rect)
        {
            DrawText(g, text, font, color, rect, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        private static void DrawText(Graphics g, string text, Font font, Color color, Rectangle rect, TextFormatFlags flags)
        {
            if (string.IsNullOrEmpty(text)) return;
            TextRenderer.DrawText(g, text, font, rect, color, flags | TextFormatFlags.NoPrefix);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            Cursor cur = Cursors.Default;
            if (_closeRect.Contains(e.Location) || _browseRect.Contains(e.Location) ||
                _installRect.Contains(e.Location) || _cancelRect.Contains(e.Location) ||
                _langRect.Contains(e.Location))
                cur = Cursors.Hand;
            else if (!_done && (_desktopRect.Contains(e.Location) || _startRect.Contains(e.Location) || _shellRect.Contains(e.Location)))
                cur = Cursors.Hand;
            if (Cursor != cur) Cursor = cur;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            if (_closeRect.Contains(e.Location)) { TryClose(); return; }
            if (_langRect.Contains(e.Location)) { ShowLanguageMenu(); return; }
            if (e.Y < I(64))
            {
                ReleaseCapture();
                SendMessage(Handle, 0xA1, (IntPtr)0x2, IntPtr.Zero);
                return;
            }

            if (_done)
            {
                if (_installRect.Contains(e.Location)) { LaunchInstalled(); Close(); return; }
                if (_cancelRect.Contains(e.Location)) { Close(); return; }
                return;
            }

            if (_browseRect.Contains(e.Location)) { Browse(); return; }
            if (_installRect.Contains(e.Location)) { StartInstall(); return; }
            if (_cancelRect.Contains(e.Location)) { TryClose(); return; }
            if (_desktopRect.Contains(e.Location)) { _desktop = !_desktop; Invalidate(); return; }
            if (_startRect.Contains(e.Location)) { _start = !_start; Invalidate(); return; }
            if (_shellRect.Contains(e.Location)) { _shell = !_shell; Invalidate(); return; }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Escape) TryClose();
        }

        private void ShowLanguageMenu()
        {
            var menu = new ContextMenuStrip();
            menu.ShowImageMargin = false;
            menu.Font = _bodyFont;
            menu.BackColor = Color.FromArgb(250, 251, 253);
            menu.ForeColor = Color.FromArgb(38, 43, 52);
            foreach (string code in SetupLang.Codes)
            {
                var item = new ToolStripMenuItem(SetupLang.NativeName(code));
                item.Name = code;
                item.Checked = string.Equals(code, SetupLang.Code, StringComparison.OrdinalIgnoreCase);
                item.Click += delegate(object sender, EventArgs e)
                {
                    var mi = sender as ToolStripMenuItem;
                    if (mi == null) return;
                    SetupLang.Set(mi.Name);
                    Text = SetupLang.T("appTitle");
                    if (_done) _status = SetupLang.T("installed");
                    else if (_installing) _status = SetupLang.T("wait");
                    else _status = SetupLang.T("ready");
                    _error = null;
                    Invalidate();
                };
                menu.Items.Add(item);
            }
            menu.Closed += delegate { menu.Dispose(); };
            menu.Show(this, new Point(_langRect.X, _langRect.Bottom + I(2)));
        }

        private void TryClose()
        {
            if (_installing)
            {
                _status = SetupLang.T("wait");
                Invalidate();
                return;
            }
            Close();
        }

        private void Browse()
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = SetupLang.T("chooseFolder");
                dlg.ShowNewFolderButton = true;
                string current = _pathBox.Text.Trim();
                if (Directory.Exists(current)) dlg.SelectedPath = current;
                if (dlg.ShowDialog(this) == DialogResult.OK) _pathBox.Text = dlg.SelectedPath;
            }
        }

        private void StartInstall()
        {
            if (_installing) return;
            string dir = _pathBox.Text.Trim();
            if (string.IsNullOrWhiteSpace(dir))
            {
                MessageBox.Show(this, SetupLang.T("chooseDir"), SetupLang.T("appTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try
            {
                string full = Path.GetFullPath(dir);
                string root = Path.GetPathRoot(full);
                if (string.Equals(full.TrimEnd('\\', '/'), root.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show(this, SetupLang.T("rootDir"), SetupLang.T("appTitle"),
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, SetupLang.T("invalidDir") + "\r\n\r\n" + ex.Message, SetupLang.T("appTitle"),
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (Installer.IsRunning())
            {
                DialogResult r = MessageBox.Show(this,
                    SetupLang.T("running"),
                    SetupLang.T("appTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (r != DialogResult.Yes) return;
                Installer.CloseRunning();
                if (Installer.IsRunning())
                {
                    MessageBox.Show(this, SetupLang.T("stillRunning"), SetupLang.T("appTitle"),
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            _installing = true;
            _done = false;
            _error = null;
            _progress = 0;
            _status = SetupLang.T("prep");
            _pathBox.Visible = false;
            Invalidate();

            var opt = new InstallOptions();
            opt.Architecture = _arch;
            opt.Directory = dir;
            opt.DesktopShortcut = _desktop;
            opt.StartMenuShortcut = _start;
            opt.ShellIntegration = _shell;
            opt.LaunchAfterInstall = false;

            var thread = new Thread(delegate()
            {
                try
                {
                    Installer.Install(opt, delegate(int p, string s)
                    {
                        Ui(delegate
                        {
                            _progress = p;
                            _status = s;
                            Invalidate();
                        });
                    });
                    Ui(delegate
                    {
                        _progress = 100;
                        _installing = false;
                        _done = true;
                        _status = SetupLang.T("installed");
                        Invalidate();
                    });
                }
                catch (Exception ex)
                {
                    Ui(delegate
                    {
                        _installing = false;
                        _error = ex.Message;
                        _pathBox.Visible = true;
                        _status = SetupLang.T("failed");
                        Invalidate();
                    });
                }
            });
            thread.IsBackground = true;
            thread.Start();
        }

        private void Ui(Action action)
        {
            if (action == null) return;
            try
            {
                if (IsDisposed) return;
                if (InvokeRequired) BeginInvoke(new MethodInvoker(delegate { action(); }));
                else action();
            }
            catch { }
        }

        private void LaunchInstalled()
        {
            try
            {
                string exe = Path.Combine(_pathBox.Text.Trim(), "NovaOffice.exe");
                if (File.Exists(exe)) Process.Start(new ProcessStartInfo(exe) { WorkingDirectory = Path.GetDirectoryName(exe), UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, SetupLang.T("launchFail") + "\r\n\r\n" + ex.Message, SetupLang.T("appTitle"),
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (_installing)
            {
                e.Cancel = true;
                _status = SetupLang.T("wait");
                Invalidate();
                return;
            }
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _brandFont.Dispose(); } catch { }
                try { _brandSubFont.Dispose(); } catch { }
                try { _titleFont.Dispose(); } catch { }
                try { _subFont.Dispose(); } catch { }
                try { _labelFont.Dispose(); } catch { }
                try { _bodyFont.Dispose(); } catch { }
                try { _smallFont.Dispose(); } catch { }
                try { _buttonFont.Dispose(); } catch { }
                try { _badgeFont.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
    }
}

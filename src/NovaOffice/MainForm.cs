using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;
using NovaOffice.Ai;
using NovaOffice.Doc;
using NovaOffice.IO;
using NovaOffice.Sheet;
using NovaOffice.Slide;
using NovaOffice.Resources;
using NovaOffice.UI;

namespace NovaOffice
{
    /// <summary>主窗体：纯黑标题栏 + 自绘 Ribbon + 文档标签 + 编辑器 + 状态栏。</summary>
    public class MainForm : Form
    {
        private int TitleH { get { return UiScale.I(40); } }
        private int StatusH { get { return UiScale.I(28); } }

        private readonly List<IEditor> _editors = new List<IEditor>();
        private readonly List<string> _paths = new List<string>();
        private readonly List<string> _titles = new List<string>();
        private int _active = -1;

        private readonly StartScreen _start;
        private readonly Ribbon _ribbon;
        private readonly DocTabStrip _tabs;
        private readonly StatusBarView _status;
        private readonly Flyout _flyout;

        private Rectangle _closeRect, _maxRect, _minRect, _gearRect;
        private int _hoverBtn = -1;
        private readonly MouseFilter _filter;

        public string InitialFile;

        public MainForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(1080, 680);
            KeyPreview = true;
            AllowDrop = true;
            DoubleBuffered = true;
            BackColor = Theme.Paper;
            Font = UiScale.UiFont(9f);
            Text = AppInfo.Product;
            Lang.Changed += OnLanguageChanged;

            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var wa = Screen.PrimaryScreen.WorkingArea;
            Width = Math.Min(1380, wa.Width - 60);
            Height = Math.Min(880, wa.Height - 60);
            MaximizedBounds = wa;

            _start = new StartScreen();
            _ribbon = new Ribbon();
            _tabs = new DocTabStrip();
            _status = new StatusBarView();
            _flyout = new Flyout();

            Controls.Add(_start);
            Controls.Add(_ribbon);
            Controls.Add(_tabs);
            Controls.Add(_status);
            Controls.Add(_flyout);

            _start.NewRequested += kind => NewDocument(kind);
            _start.OpenRequested += OpenDialog;
            _start.AiRequested += OpenAiStudio;
            _start.TemplateRequested += OpenTemplateLibrary;
            _start.RecentOpen += OpenFileSafe;

            _ribbon.Command += Execute;
            _ribbon.TabSelected += i => BuildRibbon(i);

            _tabs.TabSelected += SetActive;
            _tabs.TabClosed += CloseTab;
            _tabs.NewClicked += () => NewDocument(ActiveKind == EditorKind.None ? EditorKind.Doc : ActiveKind);

            _flyout.Choose += FlyoutChoose;

            _filter = new MouseFilter(this);
            Application.AddMessageFilter(_filter);

            ShowStart();
            LayoutUI();
            ApplyUiScale();
            ApplyLanguage();
        }

        private EditorKind ActiveKind
        {
            get { return _active >= 0 && _active < _editors.Count ? _editors[_active].Kind : EditorKind.None; }
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            try
            {
                ShellIntegration.EnsureTemplates();
                if (ShellIntegration.AutoRegister && !ShellIntegration.IsEnabled()) ShellIntegration.Register();
            }
            catch { }

            if (!string.IsNullOrEmpty(InitialFile))
            {
                string f = InitialFile;
                InitialFile = null;
                BeginInvoke(new Action(() => OpenFileSafe(f)));
            }
            LayoutUI();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            for (int i = 0; i < _editors.Count; i++)
            {
                if (!ConfirmClose(i)) { e.Cancel = true; return; }
            }
            Application.RemoveMessageFilter(_filter);
            Lang.Changed -= OnLanguageChanged;
            base.OnFormClosing(e);
        }

        // ---------------- 布局 ----------------

        private void LayoutUI()
        {
            if (_start == null || _ribbon == null || _tabs == null || _status == null) return;
            if (_active < 0)
            {
                _start.Visible = true;
                _start.Bounds = new Rectangle(0, TitleH, ClientSize.Width, Math.Max(0, ClientSize.Height - TitleH));
                _ribbon.Visible = false;
                _tabs.Visible = false;
                _status.Visible = false;
                foreach (var ed in _editors) ed.View.Visible = false;
                return;
            }

            _start.Visible = false;
            _ribbon.Visible = true;
            _tabs.Visible = true;
            _status.Visible = true;

            _ribbon.SetBounds(0, TitleH, ClientSize.Width, _ribbon.Height);
            _tabs.SetBounds(0, TitleH + _ribbon.Height, ClientSize.Width, DocTabStrip.HeightPx);
            int top = TitleH + _ribbon.Height + DocTabStrip.HeightPx;
            int bottom = ClientSize.Height - StatusH;
            foreach (var ed in _editors)
            {
                ed.View.Visible = false;
                ed.View.SetBounds(0, top, ClientSize.Width, Math.Max(120, bottom - top));
            }
            if (_active >= 0) _editors[_active].View.Visible = true;
            _status.SetBounds(0, ClientSize.Height - StatusH, ClientSize.Width, StatusH);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutUI();
            Invalidate();
        }

        // ---------------- 标题栏 ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Theme.Paper);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int th = TitleH;

            using (var b = new SolidBrush(Theme.Ink)) g.FillRectangle(b, 0, 0, Width, th);

            using (var b = new SolidBrush(Theme.Accent))
                g.FillRectangle(b, UiScale.I(14), UiScale.I(10), UiScale.I(3), UiScale.I(20));
            using (var b = new SolidBrush(Color.White))
                g.DrawString("NOVA", UiScale.NumFont(11f, FontStyle.Bold), b, UiScale.F(25), UiScale.F(6));
            using (var b = new SolidBrush(Color.FromArgb(118, 126, 138)))
                g.DrawString("OFFICE", UiScale.NumFont(7f, FontStyle.Bold), b, UiScale.F(26), UiScale.F(23));

            using (var p = new Pen(Color.FromArgb(48, 52, 62)))
                g.DrawLine(p, UiScale.F(104), UiScale.F(11), UiScale.F(104), UiScale.F(29));

            string title = _active >= 0 && _active < _titles.Count ? _titles[_active] : Lang.S("开始");
            bool dirty = _active >= 0 && _editors[_active].IsDirty;
            var tf = UiScale.UiFont(10f, FontStyle.Bold);
            int avail = Width - UiScale.I(104) - UiScale.I(250);
            Theme.UiText(g, Theme.Ellipsis(g, title, tf, avail), tf, Color.White,
                new Rectangle(UiScale.I(116), UiScale.I(8), avail, UiScale.I(26)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            if (dirty)
            {
                int tw = Theme.Measure(g, title, tf);
                using (var b = new SolidBrush(Theme.Accent))
                    g.FillEllipse(b, UiScale.I(120) + Math.Min(tw, avail - UiScale.I(10)), UiScale.I(19), UiScale.I(6), UiScale.I(6));
            }

            Theme.UiText(g, "GDI+ DESKTOP SUITE", UiScale.NumFont(7.5f), Color.FromArgb(96, 104, 116),
                new Rectangle(Width - UiScale.I(320), UiScale.I(12), UiScale.I(128), UiScale.I(20)),
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            _closeRect = new Rectangle(Width - UiScale.I(46), 0, UiScale.I(46), th);
            _maxRect = new Rectangle(Width - UiScale.I(92), 0, UiScale.I(46), th);
            _minRect = new Rectangle(Width - UiScale.I(138), 0, UiScale.I(46), th);
            _gearRect = new Rectangle(Width - UiScale.I(182), 0, UiScale.I(40), th);

            if (_hoverBtn == 4)
            {
                using (var b = new SolidBrush(Theme.Ink2)) g.FillRectangle(b, _gearRect);
            }
            Icons.Draw(g, "settings", new RectangleF(_gearRect.X + UiScale.F(11), _gearRect.Y + UiScale.F(12), UiScale.F(18), UiScale.F(18)),
                _hoverBtn == 4 ? Theme.Accent : Color.FromArgb(168, 176, 188));

            PaintCaptionButton(g, _minRect, 1, _hoverBtn == 1);
            PaintCaptionButton(g, _maxRect, 2, _hoverBtn == 2);
            PaintCaptionButton(g, _closeRect, 3, _hoverBtn == 3);

            using (var p = new Pen(Color.FromArgb(22, 24, 29), 1))
                g.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
        }

        private void PaintCaptionButton(Graphics g, Rectangle r, int kind, bool hot)
        {
            if (hot)
            {
                using (var b = new SolidBrush(kind == 3 ? Theme.Warn : Theme.Ink3)) g.FillRectangle(b, r);
            }
            var c = Color.White;
            float cx = r.X + r.Width / 2f, cy = r.Y + r.Height / 2f;
            float d = UiScale.F(6);
            using (var p = new Pen(c, 1f))
            {
                if (kind == 1)
                {
                    g.DrawLine(p, cx - d, cy + UiScale.F(4), cx + d, cy + UiScale.F(4));
                }
                else if (kind == 2)
                {
                    if (WindowState == FormWindowState.Maximized)
                    {
                        g.DrawRectangle(p, cx - d, cy - UiScale.F(3), UiScale.F(9), UiScale.F(8));
                        g.DrawRectangle(p, cx - UiScale.F(2), cy - d, UiScale.F(9), UiScale.F(8));
                    }
                    else
                    {
                        g.DrawRectangle(p, cx - d, cy - d, UiScale.F(12), UiScale.F(12));
                    }
                }
                else
                {
                    g.DrawLine(p, cx - d, cy - d, cx + d, cy + d);
                    g.DrawLine(p, cx + d, cy - d, cx - d, cy + d);
                }
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hover = -1;
            if (_closeRect.Contains(e.Location)) hover = 3;
            else if (_maxRect.Contains(e.Location)) hover = 2;
            else if (_minRect.Contains(e.Location)) hover = 1;
            else if (_gearRect.Contains(e.Location)) hover = 4;
            if (hover != _hoverBtn)
            {
                _hoverBtn = hover;
                Cursor = hover >= 0 ? Cursors.Hand : Cursors.Default;
                Invalidate(new Rectangle(0, 0, Width, TitleH));
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverBtn = -1;
            Cursor = Cursors.Default;
            Invalidate(new Rectangle(0, 0, Width, TitleH));
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            HideFlyoutIfOutside(PointToScreen(e.Location));

            if (e.Y >= TitleH) return;

            if (_closeRect.Contains(e.Location)) { Close(); return; }
            if (_maxRect.Contains(e.Location)) { ToggleMaximize(); return; }
            if (_minRect.Contains(e.Location)) { WindowState = FormWindowState.Minimized; return; }
            if (_gearRect.Contains(e.Location)) { ToggleFlyout(); return; }

            ReleaseCapture();
            SendMessage(Handle, 0xA1, 0x2, 0);
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (e.Y < TitleH && !_closeRect.Contains(e.Location) && !_maxRect.Contains(e.Location) &&
                !_minRect.Contains(e.Location) && !_gearRect.Contains(e.Location))
                ToggleMaximize();
        }

        private void ToggleMaximize()
        {
            WindowState = WindowState == FormWindowState.Maximized ? FormWindowState.Normal : FormWindowState.Maximized;
        }

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

        protected override void WndProc(ref Message m)
        {
            const int WM_NCHITTEST = 0x84;
            if (m.Msg == WM_NCHITTEST && WindowState == FormWindowState.Normal)
            {
                base.WndProc(ref m);
                var p = PointToClient(new Point(m.LParam.ToInt32()));
                const int edge = 5;
                bool l = p.X <= edge, r = p.X >= Width - edge, t = p.Y <= edge && p.Y >= 0, b = p.Y >= Height - edge;
                if (l && t) m.Result = (IntPtr)13;
                else if (r && t) m.Result = (IntPtr)14;
                else if (l && b) m.Result = (IntPtr)16;
                else if (r && b) m.Result = (IntPtr)17;
                else if (l) m.Result = (IntPtr)10;
                else if (r) m.Result = (IntPtr)11;
                else if (t) m.Result = (IntPtr)12;
                else if (b) m.Result = (IntPtr)15;
                return;
            }
            base.WndProc(ref m);
        }

        // ---------------- 启动页 / 浮层 ----------------

        private void ShowStart()
        {
            _active = -1;
            _start.Visible = true;
            _start.ReloadRecent();
            _ribbon.Visible = false;
            _tabs.Visible = false;
            _status.Visible = false;
            Text = AppInfo.Product + " — " + Lang.S("开始");
            LayoutUI();
            Invalidate();
        }

        private void ToggleFlyout()
        {
            if (_flyout.Visible) { _flyout.Visible = false; return; }
            var entries = new List<FlyoutEntry>();
            entries.Add(new FlyoutEntry("ai", "AI 创作", "自然语言生成可编辑文档"));
            entries.Add(new FlyoutEntry("templates", "模板资源库", "全球免费 PPTX / DOCX / XLSX · Ctrl+Shift+T"));
            entries.Add(new FlyoutEntry("palette", "快捷命令面板", "搜索并执行任意命令 · Ctrl+K"));
            entries.Add(new FlyoutEntry("ui-plus", "界面放大 +10%", Lang.S("当前 ") + UiScale.Percent + "%" + Lang.S(" · 仅放大界面，不改文档字号")));
            entries.Add(new FlyoutEntry("ui-minus", "界面缩小 -10%", Lang.S("当前 ") + UiScale.Percent + "%"));
            entries.Add(new FlyoutEntry("ui-reset", "界面缩放恢复 100%", Lang.S("当前 ") + UiScale.Percent + "%"));
            entries.Add(new FlyoutEntry("shell", "桌面右键新建", "在桌面 / 资源管理器中新建 NOVA 文档")
            {
                Toggle = true,
                Checked = ShellIntegration.IsEnabled()
            });
            entries.Add(new FlyoutEntry("blank", "重建空白模板", "写入 Templates 目录"));
            entries.Add(new FlyoutEntry("folder", "打开程序目录", ShellIntegration.AppDir));
            entries.Add(new FlyoutEntry("about", "关于 / 语言 / MIT", "v" + AppInfo.Version + " · MIT · " + Lang.NativeName));
            _flyout.SetEntries(entries);
            int fw = Math.Max(UiScale.I(306), _flyout.PreferredWidth);
            _flyout.Bounds = new Rectangle(Width - fw - UiScale.I(12), TitleH + UiScale.I(2), fw, _flyout.Height);
            _flyout.Visible = true;
            _flyout.BringToFront();
        }

        private void FlyoutChoose(string id)
        {
            _flyout.Visible = false;
            if (id == "ai") { OpenAiStudio(); return; }
            if (id == "templates") { OpenTemplateLibrary(); return; }
            if (id == "palette") { ShowCommandPalette(); return; }
            if (id == "ui-plus") { ChangeUiScale(10); return; }
            if (id == "ui-minus") { ChangeUiScale(-10); return; }
            if (id == "ui-reset") { UiScale.Set(1.0f); ApplyUiScale(); return; }
            if (id == "shell")
            {
                if (ShellIntegration.IsEnabled())
                {
                    ShellIntegration.Unregister();
                    ShellIntegration.AutoRegister = false;
                    MessageBox.Show(this, Lang.S("已从桌面右键菜单移除。可随时在此重新启用。"), AppInfo.Product,
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    try
                    {
                        ShellIntegration.Register();
                        ShellIntegration.AutoRegister = true;
                        MessageBox.Show(this, Lang.S("已注册桌面右键「新建」：文字文档 / 电子表格 / 演示文稿。\n如资源管理器未刷新，注销或重启后可立即看到。"),
                            AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(this, Lang.S("注册失败：") + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
            }
            else if (id == "blank")
            {
                try
                {
                    ShellIntegration.EnsureTemplates(true);
                    MessageBox.Show(this, Lang.S("已在以下目录重建三种空白模板：\n") + ShellIntegration.TemplatesDir,
                        AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, Lang.S("生成模板失败：") + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            else if (id == "folder")
            {
                try { System.Diagnostics.Process.Start("explorer.exe", "\"" + ShellIntegration.AppDir + "\""); } catch { }
            }
            else if (id == "about")
            {
                OpenAbout();
            }
        }

        internal void HideFlyoutIfOutside(Point screenPoint)
        {
            if (!_flyout.Visible) return;
            var p = PointToClient(screenPoint);
            if (!_flyout.Bounds.Contains(p) && !_gearRect.Contains(p)) _flyout.Visible = false;
        }

        private class MouseFilter : IMessageFilter
        {
            private readonly MainForm _owner;
            public MouseFilter(MainForm owner) { _owner = owner; }
            public bool PreFilterMessage(ref Message m)
            {
                if (m.Msg == 0x0201) _owner.HideFlyoutIfOutside(Cursor.Position);
                return false;
            }
        }

        // ---------------- 文档管理 ----------------

        private IEditor MakeEditor(EditorKind kind)
        {
            switch (kind)
            {
                case EditorKind.Sheet: return new SheetEditor();
                case EditorKind.Slide: return new SlideEditor();
                case EditorKind.Mail: return new Mail.MailEditor();
                case EditorKind.Notes: return new Notes.NotesEditor();
                case EditorKind.Database: return new Data.DbEditor();
                case EditorKind.Publisher: return new Publishing.PubEditor();
                default: return new DocEditor();
            }
        }

        private static string BaseName(EditorKind kind)
        {
            if (kind == EditorKind.Sheet) return Lang.S("未命名表格");
            if (kind == EditorKind.Slide) return Lang.S("未命名演示");
            if (kind == EditorKind.Mail) return Lang.S("未命名邮件");
            if (kind == EditorKind.Notes) return Lang.S("未命名笔记");
            if (kind == EditorKind.Database) return Lang.S("未命名数据库");
            if (kind == EditorKind.Publisher) return Lang.S("未命名出版物");
            return Lang.S("未命名文档");
        }

        private string UniqueTitle(EditorKind kind)
        {
            string baseName = BaseName(kind);
            string name = baseName;
            int n = 2;
            while (_titles.Contains(name)) { name = baseName + " " + n; n++; }
            return name;
        }

        private void NewDocument(EditorKind kind)
        {
            if (kind == EditorKind.None) kind = EditorKind.Doc;
            CommitActiveEdit();

            var ed = MakeEditor(kind);
            ed.StateChanged += OnEditorState;
            ed.NewBlank();
            _editors.Add(ed);
            _paths.Add(null);
            _titles.Add(UniqueTitle(kind));
            if (ed is DocEditor) ((DocEditor)ed).SetTitle(_titles[_editors.Count - 1]);
            Controls.Add(ed.View);
            LayoutUI();

            SetActive(_editors.Count - 1);
            ed.View.Focus();
        }

        private void SetActive(int index)
        {
            if (index < 0 || index >= _editors.Count) { ShowStart(); return; }
            _active = index;
            _start.Visible = false;
            _ribbon.Visible = true;
            _tabs.Visible = true;
            _status.Visible = true;

            foreach (var ed in _editors) ed.View.Visible = false;
            _editors[_active].View.Visible = true;
            _editors[_active].View.BringToFront();

            _ribbon.SetActiveTab(0);
            BuildRibbon(0);
            RefreshChrome();
            SyncRibbonStates();
            LayoutUI();
            _editors[_active].View.Focus();
            Invalidate();
        }

        private void RefreshChrome()
        {
            if (_active < 0) return;
            var tabs = new List<TabInfo>();
            for (int i = 0; i < _editors.Count; i++)
                tabs.Add(new TabInfo { Title = _titles[i], Dirty = _editors[i].IsDirty, Kind = _editors[i].Kind });
            _tabs.SetTabs(tabs, _active);

            _status.Info = _editors[_active].StatusInfo;
            _status.Invalidate();

            string title = _titles[_active] + (_editors[_active].IsDirty ? " *" : "");
            Text = title + " — " + AppInfo.Product;
            Invalidate(new Rectangle(0, 0, Width, TitleH));
        }

        private void OnEditorState(object sender, EventArgs e)
        {
            RefreshChrome();
            SyncRibbonStates();
            Invalidate(new Rectangle(0, 0, Width, TitleH));
        }

        private void CommitActiveEdit()
        {
            if (_active >= 0 && _active < _editors.Count)
            {
                var se = _editors[_active] as SlideEditor;
                if (se != null) { try { se.Focus(); } catch { } }
            }
        }

        private void CloseTab(int index)
        {
            if (index < 0 || index >= _editors.Count) return;
            if (!ConfirmClose(index)) return;

            int old = _active;
            var ed = _editors[index];
            ed.StateChanged -= OnEditorState;
            _editors.RemoveAt(index);
            _paths.RemoveAt(index);
            _titles.RemoveAt(index);
            Controls.Remove(ed.View);
            ed.View.Dispose();

            if (_editors.Count == 0)
            {
                ShowStart();
                return;
            }

            if (index < old) _active = old - 1;
            else if (index == old) _active = Math.Min(index, _editors.Count - 1);
            else _active = old;

            SetActive(_active);
        }

        private bool ConfirmClose(int index)
        {
            if (!_editors[index].IsDirty) return true;
            var r = MessageBox.Show(this, Lang.F("「{0}」有未保存的修改。\n\n是否保存？", _titles[index]),
                AppInfo.Product, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Cancel) return false;
            if (r == DialogResult.Yes) return SaveEditor(index);
            return true;
        }

        private bool SaveEditor(int index)
        {
            if (string.IsNullOrEmpty(_paths[index])) return SaveEditorAs(index);
            try
            {
                _editors[index].SaveTo(_paths[index]);
                RecentFiles.Add(_paths[index]);
                RefreshChrome();
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, Lang.S("保存失败：") + "\n" + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
        }

        private bool SaveEditorAs(int index)
        {
            var ed = _editors[index];
            string filter;
            string ext;
            if (ed.Kind == EditorKind.Sheet)
            {
                filter = Lang.S("NOVA 电子表格 (*.nvxls)|*.nvxls|Excel 工作簿 (*.xlsx)|*.xlsx|CSV 文本 (*.csv)|*.csv");
                ext = ".xlsx";
            }
            else if (ed.Kind == EditorKind.Slide)
            {
                filter = Lang.S("NOVA 演示文稿 (*.nvppt)|*.nvppt|PowerPoint 演示文稿 (*.pptx)|*.pptx");
                ext = ".pptx";
            }
            else
            {
                filter = Lang.S("NOVA 文字文档 (*.nvdoc)|*.nvdoc|Word 文档 (*.docx)|*.docx");
                ext = ".docx";
            }

            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = Lang.S("另存为");
                dlg.Filter = filter;
                dlg.FilterIndex = 2;
                dlg.DefaultExt = ext.TrimStart('.');
                dlg.AddExtension = true;
                dlg.OverwritePrompt = true;
                dlg.FileName = _titles[index] + ext;
                if (dlg.ShowDialog(this) != DialogResult.OK) return false;

                try
                {
                    ed.SaveTo(dlg.FileName);
                    _paths[index] = dlg.FileName;
                    _titles[index] = Path.GetFileNameWithoutExtension(dlg.FileName);
                    if (ed is DocEditor) ((DocEditor)ed).SetTitle(_titles[index]);
                    RecentFiles.Add(dlg.FileName);
                    RefreshChrome();
                    _tabs.SetTabs(TabList(), _active);
                    return true;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, Lang.S("保存失败：") + "\n" + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
            }
        }

        private List<TabInfo> TabList()
        {
            var tabs = new List<TabInfo>();
            for (int i = 0; i < _editors.Count; i++)
                tabs.Add(new TabInfo { Title = _titles[i], Dirty = _editors[i].IsDirty, Kind = _editors[i].Kind });
            return tabs;
        }

        // ---------------- 打开 ----------------

        private void OpenDialog()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = Lang.S("打开文档");
                dlg.Filter = Lang.S("NOVA 与 Office 文档 (*.nvdoc;*.nvxls;*.nvppt;*.nvnb;*.nvdb;*.nvpub;*.eml;*.docx;*.xlsx;*.pptx)|*.nvdoc;*.nvxls;*.nvppt;*.nvnb;*.nvdb;*.nvpub;*.eml;*.docx;*.xlsx;*.pptx")
                    + "|" + Lang.S("Word 文档 (*.docx;*.doc;*.rtf)|*.docx;*.doc;*.rtf")
                    + "|" + Lang.S("Excel 工作簿 (*.xlsx;*.xls;*.csv;*.tsv)|*.xlsx;*.xls;*.csv;*.tsv")
                    + "|" + Lang.S("PowerPoint 演示 (*.pptx;*.ppt)|*.pptx;*.ppt")
                    + "|" + Lang.S("邮件 (*.eml)|*.eml")
                    + "|" + Lang.S("NOVA 笔记 / 数据库 / 出版物 (*.nvnb;*.nvdb;*.nvpub)|*.nvnb;*.nvdb;*.nvpub")
                    + "|" + Lang.S("所有文件 (*.*)|*.*");
                if (dlg.ShowDialog(this) == DialogResult.OK) OpenFileSafe(dlg.FileName);
            }
        }

        private void OpenFileSafe(string path)
        {
            try { OpenFile(path); }
            catch (Exception ex)
            {
                MessageBox.Show(this, Lang.S("无法打开文件：") + "\n" + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void OpenFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                MessageBox.Show(this, Lang.S("文件不存在：") + "\n" + path, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string ext = Path.GetExtension(path).ToLowerInvariant();
            var kind = ShellIntegration.KindOf(ext);
            if (kind == EditorKind.None)
            {
                MessageBox.Show(this, Lang.S("暂不支持该文件类型：") + ext + "\n\n" + Lang.S("支持：") + "docx / doc / rtf / xlsx / xls / csv / tsv / pptx / ppt / eml / nvdoc / nvxls / nvppt / nvnb / nvdb / nvpub",
                    AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string loadPath = path;
            bool converted = false;
            if (LegacyConvert.IsLegacy(path))
            {
                string err;
                loadPath = LegacyConvert.Convert(path, out err);
                if (loadPath == null)
                {
                    MessageBox.Show(this, err, Lang.S("旧版格式"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                converted = true;
            }

            var ed = MakeEditor(kind);
            try
            {
                ed.LoadFile(loadPath);
            }
            catch (Exception ex)
            {
                ed.View.Dispose();
                if (converted) { try { File.Delete(loadPath); } catch { } }
                MessageBox.Show(this, Lang.S("文件格式无法解析：") + "\n" + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            ed.StateChanged += OnEditorState;
            if (converted && !string.Equals(loadPath, path, StringComparison.OrdinalIgnoreCase))
            {
                try { File.Delete(loadPath); } catch { }
            }
            _editors.Add(ed);
            _paths.Add(converted ? null : path);
            _titles.Add(Path.GetFileNameWithoutExtension(path));
            if (ed is DocEditor) ((DocEditor)ed).SetTitle(_titles[_editors.Count - 1]);
            Controls.Add(ed.View);
            LayoutUI();
            RecentFiles.Add(path);

            SetActive(_editors.Count - 1);
            if (converted)
            {
                string target = ext == ".doc" || ext == ".rtf" ? "docx" : (ext == ".xls" || ext == ".csv" || ext == ".tsv" ? "xlsx" : "pptx");
                _status.Info = Lang.S("已用内置解析器导入 ") + ext + Lang.S("（内容级） · 保存请另存为 ") + target;
                _status.Invalidate();
            }
            ed.View.Focus();
        }

        private void OpenAiStudio()
        {
            using (var f = new AiStudioForm())
            {
                if (f.ShowDialog(this) == DialogResult.OK && f.Generated != null)
                    OpenGenerated(f.Generated);
            }
        }

        private void OpenTemplateLibrary()
        {
            using (var f = new TemplateLibraryForm())
            {
                if (f.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(f.SelectedPath))
                {
                    int before = _editors.Count;
                    OpenFileSafe(f.SelectedPath);
                    if (_editors.Count > before)
                    {
                        int i = _editors.Count - 1;
                        _paths[i] = null;
                        string title = string.IsNullOrWhiteSpace(f.SelectedTitle) ? Path.GetFileNameWithoutExtension(f.SelectedPath) : f.SelectedTitle.Trim();
                        if (title.Length > 48) title = title.Substring(0, 48);
                        _titles[i] = title;
                        if (_editors[i] is DocEditor) ((DocEditor)_editors[i]).SetTitle(_titles[i]);
                        RefreshChrome();
                        _tabs.SetTabs(TabList(), _active);
                        _status.Info = Lang.S("模板已作为新文档打开 · Ctrl+S 另存为你的文件 · 原始模板缓存未被修改");
                        _status.Invalidate();
                    }
                }
            }
        }

        private void OpenAbout()
        {
            using (var f = new AboutForm())
                f.ShowDialog(this);
        }

        private void ShowCommandPalette()
        {
            string id = CommandPalette.Show(this, BuildCommands());
            if (!string.IsNullOrEmpty(id)) Execute(id);
        }

        private List<CommandDef> BuildCommands()
        {
            var list = new List<CommandDef>();
            list.Add(new CommandDef("new", "新建文档", "文件", "Ctrl+N", "new 新建"));
            list.Add(new CommandDef("open", "打开文件", "文件", "Ctrl+O", "open 打开"));
            if (_active >= 0)
            {
                list.Add(new CommandDef("save", "保存", "文件", "Ctrl+S", "save 保存"));
                list.Add(new CommandDef("saveas", "另存为", "文件", "Ctrl+Shift+S", "save as 另存"));
                list.Add(new CommandDef("close", "关闭当前标签", "文件", "Ctrl+W", "close 关闭"));
                list.Add(new CommandDef("undo", "撤销", "编辑", "Ctrl+Z", "undo 撤销"));
                list.Add(new CommandDef("redo", "重做", "编辑", "Ctrl+Y", "redo 重做"));
                list.Add(new CommandDef("zoomin", "放大文档", "视图", "Ctrl++", "zoom in 放大"));
                list.Add(new CommandDef("zoomout", "缩小文档", "视图", "Ctrl+-", "zoom out 缩小"));
                list.Add(new CommandDef("resetzoom", "文档适配窗口", "视图", "Ctrl+0", "fit 适配"));
            }
            list.Add(new CommandDef("ai", "AI 创作工作台", "智能", "", "ai 生成 写作"));
            list.Add(new CommandDef("templates", "模板资源库", "智能", "Ctrl+Shift+T", "template 模板 下载"));
            list.Add(new CommandDef("palette", "快捷命令面板", "智能", "Ctrl+K", "command 命令"));
            list.Add(new CommandDef("ui-plus", "界面放大 10%", "界面缩放", "Ctrl+Alt++", "scale 放大 界面"));
            list.Add(new CommandDef("ui-minus", "界面缩小 10%", "界面缩放", "Ctrl+Alt+-", "scale 缩小 界面"));
            list.Add(new CommandDef("ui-reset", "界面缩放恢复 100%", "界面缩放", "Ctrl+Alt+0", "scale reset 重置"));
            list.Add(new CommandDef("about", "关于与语言", "帮助", "Ctrl+Shift+H", "about 关于 语言 mit license github"));

            if (_active >= 0)
            {
                var kind = _editors[_active].Kind;
                if (kind == EditorKind.Doc)
                {
                    AddCmd(list, "font", "选择字体", "文字", "", "font 字体");
                    AddCmd(list, "fontsize", "设置字号", "文字", "", "font size 字号");
                    AddCmd(list, "bold", "加粗", "文字", "Ctrl+B", "bold");
                    AddCmd(list, "italic", "斜体", "文字", "Ctrl+I", "italic");
                    AddCmd(list, "underline", "下划线", "文字", "Ctrl+U", "underline");
                    AddCmd(list, "strike", "删除线", "文字", "", "strike");
                    AddCmd(list, "justify", "两端对齐", "段落", "", "justify");
                    AddCmd(list, "aligncenter", "段落居中", "段落", "", "center");
                    AddCmd(list, "bullet", "项目符号", "段落", "", "bullet");
                    AddCmd(list, "table", "插入自定义表格", "插入", "", "table 表格");
                    AddCmd(list, "find", "查找", "审阅", "Ctrl+F", "find 查找");
                    AddCmd(list, "replace", "替换", "审阅", "Ctrl+H", "replace 替换");
                    AddCmd(list, "wordcount", "字数统计", "审阅", "", "word count 字数");
                    AddCmd(list, "print", "打印预览", "文件", "Ctrl+P", "print 打印");
                    AddCmd(list, "pdf", "导出 PDF", "文件", "", "pdf 导出");
                }
                else if (kind == EditorKind.Sheet)
                {
                    AddCmd(list, "sum", "对选中区域求和", "计算", "", "sum 求和");
                    AddCmd(list, "avg", "对选中区域求平均", "计算", "", "average 平均");
                    AddCmd(list, "merge", "合并单元格", "数据", "", "merge 合并");
                    AddCmd(list, "unmerge", "拆分单元格", "数据", "", "unmerge 拆分");
                    AddCmd(list, "freeze", "冻结窗格", "数据", "", "freeze 冻结");
                    AddCmd(list, "unfreeze", "取消冻结", "数据", "", "unfreeze");
                    AddCmd(list, "insertrow", "插入行", "数据", "", "insert row");
                    AddCmd(list, "insertcol", "插入列", "数据", "", "insert column");
                    AddCmd(list, "delrow", "删除行", "数据", "", "delete row");
                    AddCmd(list, "delcol", "删除列", "数据", "", "delete column");
                    AddCmd(list, "sortasc", "选区升序排序", "数据", "", "sort asc 排序");
                    AddCmd(list, "sortdesc", "选区降序排序", "数据", "", "sort desc 排序");
                    AddCmd(list, "numfmt", "切换数字格式", "格式", "", "number format 数字");
                    AddCmd(list, "autofit", "自适应列宽", "格式", "", "autofit 列宽");
                    AddCmd(list, "newsheet", "新建工作表", "工作表", "", "new sheet");
                    AddCmd(list, "renamesheet", "重命名工作表", "工作表", "", "rename sheet");
                    AddCmd(list, "delsheet", "删除工作表", "工作表", "", "delete sheet");
                    AddCmd(list, "find", "查找", "审阅", "Ctrl+F", "find 查找");
                    AddCmd(list, "replace", "替换", "审阅", "Ctrl+H", "replace 替换");
                    AddCmd(list, "print", "打印预览", "文件", "Ctrl+P", "print 打印");
                    AddCmd(list, "pdf", "导出 PDF", "文件", "", "pdf 导出");
                }
                else
                {
                    AddCmd(list, "text", "插入文本框", "插入", "", "text 文本");
                    AddCmd(list, "image", "插入图片", "插入", "", "image 图片");
                    AddCmd(list, "layout", "切换版式", "设计", "", "layout 版式");
                    AddCmd(list, "addslide", "新建幻灯片", "页面", "", "add slide");
                    AddCmd(list, "dupslide", "复制当前页", "页面", "", "duplicate slide");
                    AddCmd(list, "delslide", "删除当前页", "页面", "", "delete slide");
                    AddCmd(list, "play", "从头放映", "放映", "F5", "present play 放映");
                    AddCmd(list, "playcurrent", "从当前页放映", "放映", "Shift+F5", "present current");
                    AddCmd(list, "copyshape", "复制选中对象", "排列", "", "copy object");
                    AddCmd(list, "pasteshape", "粘贴对象", "排列", "", "paste object");
                    AddCmd(list, "front", "对象置顶", "排列", "", "front");
                    AddCmd(list, "sendback", "对象置底", "排列", "", "back");
                    AddCmd(list, "delete", "删除选中对象", "排列", "Delete", "delete");
                    AddCmd(list, "print", "打印预览", "文件", "Ctrl+P", "print 打印");
                    AddCmd(list, "pdf", "导出 PDF", "文件", "", "pdf 导出");
                }
            }
            return list;
        }

        private static void AddCmd(List<CommandDef> list, string id, string label, string group, string shortcut, string keywords)
        {
            list.Add(new CommandDef(id, label, group, shortcut, keywords));
        }

        private void ChangeUiScale(int deltaPercent)
        {
            UiScale.Nudge(deltaPercent);
            ApplyUiScale();
        }

        private void ApplyUiScale()
        {
            MinimumSize = new Size(1080, 680);
            Font = UiScale.UiFont(9f);
            _ribbon.SyncScale();
            _tabs.SyncScale();
            _status.SyncScale();
            _flyout.SyncScale();
            if (_flyout.Visible)
            {
                int fw = Math.Max(UiScale.I(306), _flyout.PreferredWidth);
                _flyout.Bounds = new Rectangle(Width - fw - UiScale.I(12), TitleH + UiScale.I(2), fw, _flyout.Height);
            }
            LayoutUI();
            _start.Invalidate();
            Invalidate();
        }

        private void OnLanguageChanged()
        {
            ApplyLanguage();
        }

        /// <summary>语言切换后即时重建外壳文案；文档正文与文件名保持原样。</summary>
        public void ApplyLanguage()
        {
            if (_flyout != null) _flyout.Visible = false;

            if (_active >= 0 && _active < _editors.Count)
            {
                int tab = _ribbon.ActiveTab;
                BuildRibbon(tab);
                SyncRibbonStates();
                string title = _titles[_active] + (_editors[_active].IsDirty ? " *" : "");
                Text = title + " — " + AppInfo.Product;
            }
            else
            {
                Text = AppInfo.Product + " — " + Lang.S("开始");
            }

            _status.RightText = AppInfo.Product + "  ·  " + Lang.S("GDI+ 全自绘 UI") + "  ·  v" + AppInfo.Version;
            if (_active >= 0 && _active < _editors.Count)
                _status.Info = _editors[_active].StatusInfo;
            else if (string.IsNullOrEmpty(_status.Info) || _status.Info == "就绪" || _status.Info == Lang.S("就绪"))
                _status.Info = Lang.S("就绪");
            _start.Invalidate();
            _tabs.Invalidate();
            _status.Invalidate();
            LayoutUI();
            Invalidate();
        }

        private void OpenGenerated(AiGenerated g)
        {
            if (g == null || g.Bytes == null) return;
            string ext = g.Kind == AiOutputKind.Sheet ? ".xlsx" : (g.Kind == AiOutputKind.Slide ? ".pptx" : ".docx");
            string dir = Path.Combine(Path.GetTempPath(), "NovaOffice", "ai");
            try { if (!Directory.Exists(dir)) Directory.CreateDirectory(dir); } catch { }
            string file = Path.Combine(dir, "nova-ai-" + DateTime.Now.Ticks + ext);
            try
            {
                File.WriteAllBytes(file, g.Bytes);
                OpenFile(file);
                if (_editors.Count == 0) return;
                int i = _editors.Count - 1;
                _paths[i] = null;
                string title = (g.Title ?? Lang.S("AI 生成内容")).Replace("\r", " ").Replace("\n", " ").Trim();
                if (title.Length > 32) title = title.Substring(0, 32);
                if (title.Length == 0) title = Lang.S("AI 生成内容");
                _titles[i] = title;
                if (_editors[i] is DocEditor) ((DocEditor)_editors[i]).SetTitle(title);
                _editors[i].MarkDirty();
                RefreshChrome();
                _tabs.SetTabs(TabList(), _active);
                _status.Info = Lang.S("AI 已生成 ") + g.Summary + Lang.S(" · 尚未保存，Ctrl+S 可另存");
                _status.Invalidate();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, Lang.S("AI 内容打开失败：") + "\n" + ex.Message, AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                try { if (File.Exists(file)) File.Delete(file); } catch { }
            }
        }

        // ---------------- Ribbon 内容 ----------------

        private RibbonItem R(string id, string label, string icon, string group, bool toggle = false)
        {
            return new RibbonItem(id, label, icon, group, toggle);
        }

        private void AddFileItems(List<RibbonItem> items)
        {
            items.Add(R("new", "新建", "plus", "文件"));
            items.Add(R("open", "打开", "open", "文件"));
            items.Add(R("save", "保存", "save", "文件"));
            items.Add(R("saveas", "另存为", "save", "文件"));
            items.Add(R("undo", "撤销", "undo", "历史"));
            items.Add(R("redo", "重做", "redo", "历史"));
            items.Add(R("print", "打印", "export", "输出"));
            items.Add(R("pdf", "导出 PDF", "export", "输出"));
            items.Add(R("close", "关闭", "close", "文件"));
        }

        private void BuildRibbon(int tab)
        {
            if (_active < 0) return;
            var kind = _editors[_active].Kind;
            var tabs = new List<string>();
            var items = new List<RibbonItem>();

            if (kind == EditorKind.Mail)
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("邮件"));
                if (tab == 0)
                {
                    items.Add(R("new", "新建", "new", "文件"));
                    items.Add(R("open", "打开", "open", "文件"));
                    items.Add(R("save", "保存", "save", "文件"));
                    items.Add(R("saveas", "另存为", "save", "文件"));
                    items.Add(R("close", "关闭", "close", "文件"));
                }
                else
                {
                    items.Add(R("mailattach", "添加附件", "plus", "附件"));
                    items.Add(R("maildetach", "移除附件", "delete", "附件"));
                    items.Add(R("mailsend", "发送邮件", "next", "发送"));
                    items.Add(R("mailsmtp", "SMTP 设置", "settings", "发送"));
                }
            }
            else if (kind == EditorKind.Notes)
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("开始")); tabs.Add(Lang.S("插入"));
                if (tab == 0)
                {
                    AddFileItems(items);
                }
                else if (tab == 1)
                {
                    items.Add(R("notebold", "加粗", "bold", "字符", true));
                    items.Add(R("noteitalic", "斜体", "italic", "字符", true));
                    items.Add(R("noteunderline", "下划线", "underline", "字符", true));
                    items.Add(R("notebullet", "项目符号", "bullet", "段落"));
                    items.Add(R("notefont", "字体", "text", "字符"));
                    items.Add(R("notecolor", "字色", "color", "字符"));
                }
                else
                {
                    items.Add(R("notepageadd", "新建页", "plus", "页面"));
                    items.Add(R("notepagedel", "删除页", "delete", "页面"));
                    items.Add(R("find", "查找替换", "search", "编辑"));
                }
            }
            else if (kind == EditorKind.Database)
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("表")); tabs.Add(Lang.S("数据"));
                if (tab == 0)
                {
                    AddFileItems(items);
                }
                else if (tab == 1)
                {
                    items.Add(R("dbaddtable", "新建表", "plus", "表"));
                    items.Add(R("dbdeltable", "删除表", "delete", "表"));
                    items.Add(R("dbaddcol", "新增字段", "insertcol", "字段"));
                    items.Add(R("dbdelcol", "删除字段", "delcol", "字段"));
                }
                else
                {
                    items.Add(R("dbaddrow", "新增记录", "insertrow", "记录"));
                    items.Add(R("dbdelrow", "删除记录", "delrow", "记录"));
                    items.Add(R("dbsort", "按当前列排序", "sortasc", "记录"));
                    items.Add(R("dbimport", "导入 CSV", "open", "交换"));
                    items.Add(R("dbexport", "导出 CSV", "export", "交换"));
                }
            }
            else if (kind == EditorKind.Publisher)
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("开始")); tabs.Add(Lang.S("插入")); tabs.Add(Lang.S("页面"));
                if (tab == 0)
                {
                    AddFileItems(items);
                }
                else if (tab == 1)
                {
                    items.Add(R("pubedit", "编辑内容", "text", "对象"));
                    items.Add(R("pubbold", "加粗", "bold", "文字", true));
                    items.Add(R("pubitalic", "斜体", "italic", "文字", true));
                    items.Add(R("pubfontup", "增大字号", "zoomin", "文字"));
                    items.Add(R("pubfontdown", "减小字号", "zoomout", "文字"));
                    items.Add(R("pubcolor", "颜色", "color", "对象"));
                    items.Add(R("pubfront", "置于顶层", "front", "排列"));
                    items.Add(R("pubback", "置于底层", "sendback", "排列"));
                    items.Add(R("pubdelete", "删除对象", "delete", "排列"));
                }
                else if (tab == 2)
                {
                    items.Add(R("pubtext", "文字框", "text", "插入"));
                    items.Add(R("pubrect", "形状", "rect", "插入"));
                    items.Add(R("pubimage", "图片", "image", "插入"));
                }
                else
                {
                    items.Add(R("pubpageadd", "新建页", "plus", "页面"));
                    items.Add(R("pubpagedel", "删除页", "delete", "页面"));
                    items.Add(R("pubbg", "页面背景", "fill", "页面"));
                    items.Add(R("zoomin", "放大", "zoomin", "视图"));
                    items.Add(R("zoomout", "缩小", "zoomout", "视图"));
                    items.Add(R("resetzoom", "适配", "grid", "视图"));
                }
            }
            else if (kind == EditorKind.Doc)
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("开始")); tabs.Add(Lang.S("插入"));
                tabs.Add(Lang.S("页面")); tabs.Add(Lang.S("审阅")); tabs.Add(Lang.S("视图"));
                if (tab == 0)
                {
                    AddFileItems(items);
                }
                else if (tab == 1)
                {
                    items.Add(R("font", "字体", "text", "字符"));
                    items.Add(R("fontsize", "字号", "text", "字符"));
                    items.Add(R("bold", "加粗", "bold", "字符", true));
                    items.Add(R("italic", "斜体", "italic", "字符", true));
                    items.Add(R("underline", "下划线", "underline", "字符", true));
                    items.Add(R("strike", "删除线", "underline", "字符", true));
                    items.Add(R("alignleft", "左对齐", "alignleft", "段落"));
                    items.Add(R("aligncenter", "居中", "aligncenter", "段落"));
                    items.Add(R("alignright", "右对齐", "alignright", "段落"));
                    items.Add(R("justify", "两端对齐", "aligncenter", "段落"));
                    items.Add(R("color", "字色", "color", "段落"));
                    items.Add(R("highlight", "高亮", "fill", "段落"));
                    items.Add(R("clearhighlight", "清除高亮", "close", "段落"));
                    items.Add(R("bullet", "项目符号", "bullet", "段落"));
                    items.Add(R("docstyle", "样式", "text", "样式"));
                }
                else if (tab == 2)
                {
                    items.Add(R("docimage", "图片", "image", "媒体"));
                    items.Add(R("table", "自定义表格", "table", "表格"));
                    items.Add(R("tablerow", "插入行", "insertrow", "表格"));
                    items.Add(R("tablecol", "插入列", "insertcol", "表格"));
                    items.Add(R("tdelrow", "删除行", "delrow", "表格"));
                    items.Add(R("tdelcol", "删除列", "delcol", "表格"));
                    items.Add(R("comment", "批注", "text", "审阅"));
                    items.Add(R("sectionbreak", "分节符", "grid", "页面"));
                    items.Add(R("pagebreak", "分页符", "insertrow", "页面"));
                    items.Add(R("doctoc", "自动目录", "text", "目录"));
                    items.Add(R("sectionsetup", "分节设置", "text", "页面"));
                }
                else if (tab == 3)
                {
                    items.Add(R("headerfooter", "页眉页脚", "text", "页面"));
                    items.Add(R("print", "打印", "export", "输出"));
                    items.Add(R("pdf", "导出 PDF", "export", "输出"));
                    items.Add(R("saveas", "另存为", "save", "文件"));
                }
                else if (tab == 4)
                {
                    items.Add(R("copy", "复制", "duplicate", "剪贴板"));
                    items.Add(R("cut", "剪切", "delete", "剪贴板"));
                    items.Add(R("paste", "粘贴", "save", "剪贴板"));
                    items.Add(R("find", "查找", "search", "查找"));
                    items.Add(R("replace", "替换", "refresh", "查找"));
                    items.Add(R("wordcount", "字数统计", "sum", "校对"));
                    items.Add(R("trackchanges", "修订", "text", "修订", true));
                    items.Add(R("acceptrev", "接受修订", "save", "修订"));
                    items.Add(R("rejectrev", "拒绝修订", "delete", "修订"));
                    items.Add(R("selectall", "全选", "grid", "编辑"));
                }
                else
                {
                    items.Add(R("zoomin", "放大", "zoomin", "视图"));
                    items.Add(R("zoomout", "缩小", "zoomout", "视图"));
                    items.Add(R("resetzoom", "适配", "grid", "视图"));
                }
            }
            else if (kind == EditorKind.Sheet)
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("开始")); tabs.Add(Lang.S("插入"));
                tabs.Add(Lang.S("数据")); tabs.Add(Lang.S("公式")); tabs.Add(Lang.S("视图"));
                tabs.Add(Lang.S("页面"));
                if (tab == 0)
                {
                    AddFileItems(items);
                }
                else if (tab == 1)
                {
                    items.Add(R("paste", "粘贴", "save", "剪贴板"));
                    items.Add(R("copy", "复制", "duplicate", "剪贴板"));
                    items.Add(R("cut", "剪切", "delete", "剪贴板"));
                    items.Add(R("bold", "加粗", "bold", "字符", true));
                    items.Add(R("italic", "斜体", "italic", "字符", true));
                    items.Add(R("fill", "填充色", "fill", "格式"));
                    items.Add(R("color", "字色", "color", "格式"));
                    items.Add(R("alignleft", "左", "alignleft", "对齐"));
                    items.Add(R("aligncenter", "中", "aligncenter", "对齐"));
                    items.Add(R("alignright", "右", "alignright", "对齐"));
                    items.Add(R("numfmt", "数字格式", "sum", "数字"));
                    items.Add(R("merge", "合并", "grid", "合并"));
                }
                else if (tab == 2)
                {
                    items.Add(R("insertrow", "插入行", "insertrow", "行"));
                    items.Add(R("insertcol", "插入列", "insertcol", "列"));
                    items.Add(R("delrow", "删除行", "delrow", "行"));
                    items.Add(R("delcol", "删除列", "delcol", "列"));
                    items.Add(R("newsheet", "新建工作表", "plus", "工作表"));
                    items.Add(R("renamesheet", "重命名", "text", "工作表"));
                    items.Add(R("delsheet", "删除工作表", "delete", "工作表"));
                }
                else if (tab == 3)
                {
                    items.Add(R("sortasc", "升序排序", "sortasc", "排序"));
                    items.Add(R("sortdesc", "降序排序", "sortdesc", "排序"));
                    items.Add(R("autofilter", "自动筛选", "sortasc", "筛选"));
                    items.Add(R("clearfilter", "清除筛选", "close", "筛选"));
                    items.Add(R("validation", "数据验证", "check", "验证"));
                    items.Add(R("clearvalidation", "清除验证", "close", "验证"));
                    items.Add(R("condfmt", "条件格式", "fill", "分析"));
                    items.Add(R("clearcondfmt", "清除规则", "close", "分析"));
                    items.Add(R("cellcomment", "单元格批注", "text", "批注"));
                    items.Add(R("delcomment", "删除批注", "delete", "批注"));
                    items.Add(R("insertchart", "插入图表", "grid", "图表"));
                    items.Add(R("editchart", "编辑图表", "text", "图表"));
                    items.Add(R("delchart", "删除图表", "delete", "图表"));
                    items.Add(R("insertpivot", "插入透视表", "table", "透视"));
                    items.Add(R("editpivot", "编辑透视表", "text", "透视"));
                    items.Add(R("refreshpivot", "刷新透视", "refresh", "透视"));
                    items.Add(R("delpivot", "删除透视表", "delete", "透视"));
                    items.Add(R("find", "查找", "search", "查找"));
                    items.Add(R("replace", "替换", "refresh", "查找"));
                    items.Add(R("unmerge", "拆分单元格", "table", "合并"));
                    items.Add(R("freeze", "冻结窗格", "check", "窗格"));
                    items.Add(R("unfreeze", "取消冻结", "close", "窗格"));
                }
                else if (tab == 4)
                {
                    items.Add(R("sum", "自动求和", "sum", "计算"));
                    items.Add(R("avg", "平均值", "sum", "计算"));
                    items.Add(R("numfmt", "数字格式", "sum", "数字"));
                    items.Add(R("autofit", "自适应列宽", "grid", "格式"));
                }
                else if (tab == 5)
                {
                    items.Add(R("zoomin", "放大", "zoomin", "视图"));
                    items.Add(R("zoomout", "缩小", "zoomout", "视图"));
                    items.Add(R("resetzoom", "适配", "grid", "视图"));
                    items.Add(R("selectall", "全选", "grid", "编辑"));
                }
                else
                {
                    items.Add(R("print", "打印", "export", "输出"));
                    items.Add(R("pdf", "导出 PDF", "export", "输出"));
                    items.Add(R("saveas", "另存为", "save", "文件"));
                }
            }
            else
            {
                tabs.Add(Lang.S("文件")); tabs.Add(Lang.S("开始")); tabs.Add(Lang.S("插入"));
                tabs.Add(Lang.S("设计")); tabs.Add(Lang.S("放映")); tabs.Add(Lang.S("视图"));
                tabs.Add(Lang.S("页面")); tabs.Add(Lang.S("图片"));
                if (tab == 0)
                {
                    AddFileItems(items);
                }
                else if (tab == 1)
                {
                    items.Add(R("addslide", "新建页", "plus", "幻灯片"));
                    items.Add(R("layout", "版式", "grid", "幻灯片"));
                    items.Add(R("dupslide", "复制页", "duplicate", "幻灯片"));
                    items.Add(R("delslide", "删除页", "delete", "幻灯片"));
                    items.Add(R("fontup", "字号+", "text", "字符"));
                    items.Add(R("fontdown", "字号-", "text", "字符"));
                    items.Add(R("bold", "加粗", "bold", "字符", true));
                    items.Add(R("italic", "斜体", "italic", "字符", true));
                    items.Add(R("slidealign", "对齐", "aligncenter", "段落"));
                    items.Add(R("color", "字色", "color", "字符"));
                    items.Add(R("fill", "填充", "fill", "格式"));
                    items.Add(R("delete", "删除对象", "delete", "编辑"));
                }
                else if (tab == 2)
                {
                    items.Add(R("text", "文本框", "text", "对象"));
                    items.Add(R("rect", "矩形", "rect", "对象"));
                    items.Add(R("ellipse", "椭圆", "ellipse", "对象"));
                    items.Add(R("line", "直线", "rect", "对象"));
                    items.Add(R("image", "图片", "image", "媒体"));
                    items.Add(R("pptchart", "插入图表", "grid", "图表"));
                    items.Add(R("editpptchart", "编辑图表", "text", "图表"));
                    items.Add(R("smartart", "SmartArt", "grid", "图形"));
                    items.Add(R("editsmartart", "编辑 SmartArt", "text", "图形"));
                    items.Add(R("ppttable", "插入表格", "table", "表格"));
                    items.Add(R("editppttable", "编辑表格", "text", "表格"));
                    items.Add(R("pptimagecrop", "图片裁剪", "image", "图片"));
                    items.Add(R("copyshape", "复制对象", "duplicate", "剪贴板"));
                    items.Add(R("pasteshape", "粘贴对象", "save", "剪贴板"));
                    items.Add(R("front", "置顶", "front", "排列"));
                    items.Add(R("sendback", "置底", "sendback", "排列"));
                    items.Add(R("duplicate", "再制对象", "duplicate", "排列"));
                }
                else if (tab == 3)
                {
                    items.Add(R("transition", "切换", "refresh", "切换"));
                    items.Add(R("animation", "动画时间轴", "play", "动画"));
                    items.Add(R("masterapply", "应用母版", "grid", "母版"));
                    items.Add(R("mastersetup", "母版设置", "fill", "母版"));
                    items.Add(R("notes", "演讲者备注", "text", "备注"));
                    items.Add(R("bg", "背景样式", "fill", "背景"));
                    items.Add(R("bgcolor", "背景颜色", "color", "背景"));
                    items.Add(R("fillcolor", "对象填充", "fill", "对象"));
                    items.Add(R("linecolor", "对象边框", "rect", "对象"));
                    items.Add(R("textcolor", "文字颜色", "color", "对象"));
                }
                else if (tab == 4)
                {
                    items.Add(R("play", "从头放映", "play", "放映"));
                    items.Add(R("playcurrent", "从当前页", "next", "放映"));
                }
                else if (tab == 5)
                {
                    items.Add(R("zoomin", "放大", "zoomin", "视图"));
                    items.Add(R("zoomout", "缩小", "zoomout", "视图"));
                    items.Add(R("resetzoom", "适配", "grid", "视图"));
                }
                else if (tab == 6)
                {
                    items.Add(R("print", "打印", "export", "输出"));
                    items.Add(R("pdf", "导出 PDF", "export", "输出"));
                    items.Add(R("saveas", "另存为", "save", "文件"));
                }
                else
                {
                    items.Add(R("image", "插入图片", "image", "图片"));
                    items.Add(R("pptimagecrop", "图片裁剪", "image", "图片"));
                    items.Add(R("pptimagesize", "图片大小", "grid", "图片"));
                    items.Add(R("pptimagefit", "适应页面", "grid", "图片"));
                    items.Add(R("pptimagecropreset", "重置裁剪", "refresh", "图片"));
                    items.Add(R("pptimagereplace", "替换图片", "image", "图片"));
                    items.Add(R("pptfliph", "水平翻转", "refresh", "图片"));
                    items.Add(R("pptflipv", "垂直翻转", "refresh", "图片"));
                    items.Add(R("pptimageeffects", "图片效果", "spark", "图片"));
                    items.Add(R("pptimagecompress", "压缩图片", "save", "图片"));
                    items.Add(R("copyshape", "复制对象", "duplicate", "剪贴板"));
                    items.Add(R("pasteshape", "粘贴对象", "save", "剪贴板"));
                    items.Add(R("front", "置顶", "front", "排列"));
                    items.Add(R("sendback", "置底", "sendback", "排列"));
                }
            }

            items.Insert(0, R("palette", "命令", "command", "工具"));
            items.Insert(0, R("templates", "模板库", "template", "资源"));
            items.Insert(0, R("ai", "AI 创作", "spark", "智能"));
            _ribbon.SetContent(tabs, items);
            _ribbon.SetActiveTab(tab);
            LayoutUI();
        }

        // ---------------- 命令 ----------------

        private void Execute(string id)
        {
            if (id == "new") { NewDocument(ActiveKind == EditorKind.None ? EditorKind.Doc : ActiveKind); return; }
            if (id == "open") { OpenDialog(); return; }
            if (id == "ai") { OpenAiStudio(); return; }
            if (id == "templates") { OpenTemplateLibrary(); return; }
            if (id == "palette") { ShowCommandPalette(); return; }
            if (id == "ui-plus") { ChangeUiScale(10); return; }
            if (id == "ui-minus") { ChangeUiScale(-10); return; }
            if (id == "ui-reset") { UiScale.Set(1.0f); ApplyUiScale(); return; }
            if (id == "about") { OpenAbout(); return; }
            if (_active < 0) return;
            var ed = _editors[_active];

            var mail = ed as Mail.MailEditor;
            if (mail != null)
            {
                if (id == "mailattach") { mail.AttachFiles(); return; }
                if (id == "maildetach") { mail.RemoveAttachment(); return; }
                if (id == "mailsend") { mail.SendMail(this); return; }
                if (id == "mailsmtp") { mail.EditSmtp(this); return; }
            }
            var notes = ed as Notes.NotesEditor;
            if (notes != null)
            {
                switch (id)
                {
                    case "notebold": notes.ToggleBold(); return;
                    case "noteitalic": notes.ToggleItalic(); return;
                    case "noteunderline": notes.ToggleUnderline(); return;
                    case "notebullet": notes.Bullet(); return;
                    case "notefont": notes.ChooseFont(); return;
                    case "notecolor": notes.ChooseColor(); return;
                    case "notepageadd": notes.AddPage(); return;
                    case "notepagedel": notes.DeletePage(); return;
                    case "find": ShowFindDialog(false); return;
                }
            }
            var db = ed as Data.DbEditor;
            if (db != null)
            {
                switch (id)
                {
                    case "dbaddtable": db.AddTable(); return;
                    case "dbdeltable": db.DeleteTable(); return;
                    case "dbaddcol": db.AddColumn(); return;
                    case "dbdelcol": db.DeleteColumn(); return;
                    case "dbaddrow": db.AddRow(); return;
                    case "dbdelrow": db.DeleteRow(); return;
                    case "dbsort": db.SortColumn(); return;
                    case "dbimport": db.ImportCsv(); return;
                    case "dbexport": db.ExportCsv(); return;
                }
            }
            var pub = ed as Publishing.PubEditor;
            if (pub != null)
            {
                switch (id)
                {
                    case "pubtext": pub.AddText(); return;
                    case "pubrect": pub.AddRect(); return;
                    case "pubimage": pub.AddImage(); return;
                    case "pubdelete": pub.DeleteSelected(); return;
                    case "pubfront": pub.BringFront(); return;
                    case "pubback": pub.SendBack(); return;
                    case "pubbold": pub.ToggleBold(); return;
                    case "pubitalic": pub.ToggleItalic(); return;
                    case "pubfontup": pub.FontUp(); return;
                    case "pubfontdown": pub.FontDown(); return;
                    case "pubcolor": pub.ChooseColor(); return;
                    case "pubedit": pub.EditSelected(); return;
                    case "pubpageadd": pub.AddPage(); return;
                    case "pubpagedel": pub.DeletePage(); return;
                    case "pubbg": pub.ChooseBackground(); return;
                }
            }
            switch (id)
            {
                case "save": SaveEditor(_active); return;
                case "saveas": SaveEditorAs(_active); return;
                case "close": CloseTab(_active); return;
                case "undo": ed.Undo(); return;
                case "redo": ed.Redo(); return;
                case "zoomin": ed.ZoomIn(); return;
                case "zoomout": ed.ZoomOut(); return;
                case "resetzoom": ed.ResetZoom(); return;
            }

            var doc = ed as DocEditor;
            if (doc != null)
            {
                switch (id)
                {
                    case "font": ChooseDocumentFont(doc); break;
                    case "fontsize": ChooseDocumentFontSize(doc); break;
                    case "bold": doc.ToggleBold(); break;
                    case "italic": doc.ToggleItalic(); break;
                    case "underline": doc.ToggleUnderline(); break;
                    case "strike": doc.ToggleStrike(); break;
                    case "smaller": doc.ShiftFontSize(-2f); break;
                    case "bigger": doc.ShiftFontSize(2f); break;
                    case "alignleft": doc.SetAlign(HAlign.Left); break;
                    case "aligncenter": doc.SetAlign(HAlign.Center); break;
                    case "alignright": doc.SetAlign(HAlign.Right); break;
                    case "justify": doc.SetAlign(HAlign.Justify); break;
                    case "bullet": doc.ToggleBullet(); break;
                    case "color": ChooseDocumentColor(doc); break;
                    case "highlight": ChooseDocumentHighlight(doc); break;
                    case "clearhighlight": doc.ClearHighlight(); break;
                    case "pagebreak": doc.InsertPageBreak(); break;
                    case "doctoc":
                        if (doc.GenerateTableOfContents() == 0)
                            MessageBox.Show(this, "文档中没有标题 1/2/3，无法生成目录。", AppInfo.Product
                                , MessageBoxButtons.OK, MessageBoxIcon.Information);
                        break;
                    case "table": ChooseDocumentTable(doc); break;
                    case "headerfooter": ChoosePageChrome(doc); break;
                    case "sectionbreak": doc.InsertSectionBreak(); break;
                    case "sectionsetup": ChooseSectionSetup(doc); break;
                    case "docstyle": ChooseDocumentStyle(doc); break;
                    case "trackchanges": doc.ToggleTrackChanges(); break;
                    case "acceptrev": doc.AcceptAllRevisions(); break;
                    case "rejectrev": doc.RejectAllRevisions(); break;
                    case "docimage": InsertDocImage(doc); break;
                    case "comment":
                        using (var f = new CommentsForm(doc)) f.ShowDialog(this);
                        break;
                    case "tablerow": doc.TableInsertRow(); break;
                    case "tablecol": doc.TableInsertCol(); break;
                    case "tdelrow": doc.TableDeleteRow(); break;
                    case "tdelcol": doc.TableDeleteCol(); break;
                    case "copy": doc.Copy(); break;
                    case "cut": doc.Cut(); break;
                    case "paste": doc.PasteFromClipboard(); break;
                    case "selectall": doc.SelectAllContent(); break;
                    case "find": ShowFindDialog(false); break;
                    case "replace": ShowFindDialog(true); break;
                    case "wordcount": ShowDocumentStats(doc); break;
                    case "print": PrintActive(); break;
                    case "pdf": ExportPdfActive(); break;
                }
                SyncRibbonStates();
                return;
            }

            var sheet = ed as SheetEditor;
            if (sheet != null)
            {
                switch (id)
                {
                    case "bold": sheet.ToggleBold(); break;
                    case "italic": sheet.ToggleItalic(); break;
                    case "fill": ChooseSheetFill(sheet); break;
                    case "color": ChooseSheetTextColor(sheet); break;
                    case "alignleft": sheet.SetAlign(CellAlign.Left); break;
                    case "aligncenter": sheet.SetAlign(CellAlign.Center); break;
                    case "alignright": sheet.SetAlign(CellAlign.Right); break;
                    case "sum": sheet.SumSelection(); break;
                    case "avg": sheet.AverageSelection(); break;
                    case "insertrow": sheet.InsertRow(); break;
                    case "insertcol": sheet.InsertCol(); break;
                    case "delrow": sheet.DeleteRow(); break;
                    case "delcol": sheet.DeleteCol(); break;
                    case "merge": sheet.MergeSelection(); break;
                    case "unmerge": sheet.UnmergeSelection(); break;
                    case "freeze": sheet.FreezeAtActive(); break;
                    case "unfreeze": sheet.ClearFreeze(); break;
                    case "numfmt": sheet.CycleNumberFormat(); break;
                    case "sortasc": if (!sheet.SortSelection(true)) ShowSortFailure(); break;
                    case "sortdesc": if (!sheet.SortSelection(false)) ShowSortFailure(); break;
                    case "validation": ChooseSheetValidation(sheet); break;
                    case "clearvalidation": sheet.ClearValidationOnSelection(); break;
                    case "condfmt": ChooseSheetConditional(sheet); break;
                    case "clearcondfmt": sheet.ClearConditionalOnSelection(); break;
                    case "cellcomment": ChooseCellComment(sheet); break;
                    case "delcomment": sheet.DeleteCommentOnSelection(); break;
                    case "insertchart": InsertChart(sheet); break;
                    case "editchart": EditChart(sheet); break;
                    case "delchart": sheet.DeleteActiveChart(); break;
                    case "insertpivot": InsertPivot(sheet); break;
                    case "editpivot": EditPivot(sheet); break;
                    case "refreshpivot": sheet.RefreshActivePivot(); break;
                    case "delpivot": sheet.DeleteActivePivot(); break;
                    case "autofilter": ChooseSheetFilter(sheet); break;
                    case "clearfilter": sheet.ClearFilter(); break;
                    case "autofit": sheet.AutoFitSelectedColumns(); break;
                    case "newsheet": sheet.AddWorksheet(); break;
                    case "renamesheet": RenameWorksheet(sheet); break;
                    case "delsheet": DeleteWorksheet(sheet); break;
                    case "copy": sheet.Copy(); break;
                    case "cut": sheet.Cut(); break;
                    case "paste": sheet.PasteFromClipboard(); break;
                    case "selectall": sheet.SelectAllCells(); break;
                    case "find": ShowFindDialog(false); break;
                    case "replace": ShowFindDialog(true); break;
                    case "print": PrintActive(); break;
                    case "pdf": ExportPdfActive(); break;
                }
                SyncRibbonStates();
                return;
            }

            var slide = ed as SlideEditor;
            if (slide != null)
            {
                switch (id)
                {
                    case "text": slide.AddTextBox(); break;
                    case "rect": slide.AddRect(); break;
                    case "ellipse": slide.AddEllipse(); break;
                    case "line": slide.AddLine(); break;
                    case "image": InsertSlideImage(slide); break;
                    case "pptchart": InsertSlideChart(slide); break;
                    case "editpptchart": EditSlideChart(slide); break;
                    case "smartart": InsertSmartArt(slide); break;
                    case "editsmartart": EditSmartArt(slide); break;
                    case "ppttable": InsertPptTable(slide); break;
                    case "editppttable": EditPptTable(slide); break;
                    case "pptimagecrop": CropPptImage(slide); break;
                    case "pptimagesize": SetPptImageSize(slide); break;
                    case "pptimagefit": FitPptImage(slide); break;
                    case "pptimagecropreset": ResetPptImageCrop(slide); break;
                    case "pptimagereplace": ReplacePptImage(slide); break;
                    case "pptfliph": if (slide.FlipSelectedImage(true)) _status.Info = "图片已水平翻转"; break;
                    case "pptflipv": if (slide.FlipSelectedImage(false)) _status.Info = "图片已垂直翻转"; break;
                    case "pptimageeffects": EditPptImageEffects(slide); break;
                    case "pptimagecompress": CompressPptImage(slide); break;
                    case "bold": slide.ToggleBold(); break;
                    case "italic": slide.ToggleItalic(); break;
                    case "fontup": slide.GrowFont(); break;
                    case "fontdown": slide.ShrinkFont(); break;
                    case "slidealign": slide.CycleAlign(); break;
                    case "color": ChooseSlideTextColor(slide); break;
                    case "fill": slide.CycleFill(); break;
                    case "textcolor": ChooseSlideTextColor(slide); break;
                    case "fillcolor": ChooseSlideFill(slide); break;
                    case "linecolor": ChooseSlideLine(slide); break;
                    case "bgcolor": ChooseSlideBackground(slide); break;
                    case "addslide": slide.AddSlide(); break;
                    case "layout": CycleSlideLayout(slide); break;
                    case "dupslide": slide.DuplicateSlide(); break;
                    case "delslide": slide.DeleteSlide(); break;
                    case "bg": slide.CycleSlideBg(); break;
                    case "transition": slide.CycleTransition(); break;
                    case "animation": ShowAnimationTimeline(slide); break;
                    case "masterapply": ApplySlideMaster(slide); break;
                    case "mastersetup": ShowSlideMaster(slide); break;
                    case "notes": NotesForm.Show(this, slide); break;
                    case "front": slide.BringFront(); break;
                    case "sendback": slide.SendBack(); break;
                    case "delete": slide.DeleteSelected(); break;
                    case "duplicate": slide.DuplicateSelected(); break;
                    case "copyshape": slide.CopySelectedObject(); break;
                    case "pasteshape": if (!slide.PasteObject()) ShowNoObjectClipboard(); break;
                    case "play": slide.PresentFromStart(); break;
                    case "playcurrent": slide.PresentCurrent(); break;
                    case "print": PrintActive(); break;
                    case "pdf": ExportPdfActive(); break;
                }
            }
            SyncRibbonStates();
        }

        private void SyncRibbonStates()
        {
            if (_active < 0 || _active >= _editors.Count) return;
            var ed = _editors[_active];
            _ribbon.SetItemEnabled("undo", ed.CanUndo);
            _ribbon.SetItemEnabled("redo", ed.CanRedo);
            var doc = ed as DocEditor;
            if (doc != null)
            {
                _ribbon.SetItemChecked("bold", doc.CurrentBold);
                _ribbon.SetItemChecked("italic", doc.CurrentItalic);
                _ribbon.SetItemChecked("underline", doc.CurrentUnderline);
                _ribbon.SetItemChecked("strike", doc.CurrentStrike);
                _ribbon.SetItemEnabled("tablerow", doc.IsEditingTable);
                _ribbon.SetItemEnabled("tablecol", doc.IsEditingTable);
                _ribbon.SetItemEnabled("tdelrow", doc.IsEditingTable);
                _ribbon.SetItemEnabled("tdelcol", doc.IsEditingTable);
                return;
            }
            var sheet = _editors[_active] as SheetEditor;
            if (sheet != null)
            {
                _ribbon.SetItemChecked("bold", sheet.CurrentBold);
                _ribbon.SetItemChecked("italic", sheet.CurrentItalic);
                return;
            }
            var slide = _editors[_active] as SlideEditor;
            if (slide != null)
            {
                _ribbon.SetItemChecked("bold", slide.CurrentBold);
                _ribbon.SetItemChecked("italic", slide.CurrentItalic);
                bool has = slide.HasSelectedObject;
                foreach (string id in new string[] { "bold", "italic", "fontup", "fontdown", "slidealign", "color", "fill", "textcolor", "fillcolor", "linecolor", "front", "sendback", "duplicate", "delete" })
                    _ribbon.SetItemEnabled(id, has);
            }
        }


        private void InsertDocImage(DocEditor doc)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = Lang.S("插入图片");
                dlg.Filter = Lang.S("图片文件 (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp")
                    + "|" + Lang.S("所有文件 (*.*)|*.*");
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    byte[] bytes = File.ReadAllBytes(dlg.FileName);
                    using (var img = Image.FromStream(new MemoryStream(bytes)))
                    {
                        string ext = Path.GetExtension(dlg.FileName).TrimStart('.').ToLowerInvariant();
                        doc.InsertImage(bytes, img.Width, img.Height, ext);
                    }
                    _status.Info = Lang.S("已插入图片：") + Path.GetFileName(dlg.FileName);
                    _status.Invalidate();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(Lang.S("无法插入图片：") + "\r\n" + ex.Message, AppInfo.Product,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void InsertSlideImage(SlideEditor slide)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = Lang.S("插入图片");
                dlg.Filter = Lang.S("图片文件 (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp")
                    + "|" + Lang.S("所有文件 (*.*)|*.*");
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    slide.AddImage(dlg.FileName);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(Lang.S("无法插入图片：") + "\r\n" + ex.Message, AppInfo.Product,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void InsertSlideChart(SlideEditor slide)
        {
            ShowSlideChartDialog(slide, null);
        }

        private void EditSlideChart(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Chart)
            {
                MessageBox.Show(this, "请先选中一个图表对象，再编辑它的数据或类型。", "编辑图表",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            ShowSlideChartDialog(slide, el);
        }

        private void ShowSlideChartDialog(SlideEditor slide, ShEle current)
        {
            PptChartKind kind;
            string title;
            bool legend;
            System.Collections.Generic.List<string> cats;
            System.Collections.Generic.List<double> vals;
            if (PptChartForm.Show(this, current, out kind, out title, out legend, out cats, out vals) != DialogResult.OK) return;
            if (cats.Count == 0 || vals.Count == 0)
            {
                MessageBox.Show(this, "请至少输入一个分类和一个数值。", current == null ? "插入图表" : "编辑图表",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            while (cats.Count < vals.Count) cats.Add("项目 " + (cats.Count + 1));
            while (vals.Count < cats.Count) vals.Add(0);
            if (current != null) slide.UpdateSelectedChart(kind, title, legend, cats, vals);
            else slide.AddChart(kind, title, legend, cats, vals);
        }

        private void InsertSmartArt(SlideEditor slide)
        {
            string items;
            SmartLayoutKind layout;
            Color accent;
            if (!SmartArtForm.Show(this, SmartLayoutKind.List, "目标\n策略\n执行\n复盘", Color.FromArgb(0, 208, 156),
                out layout, out items, out accent)) return;
            var arr = items.Split('\n');
            slide.AddSmartArt(layout, arr, accent);
        }

        private void EditSmartArt(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.SmartArt)
            {
                MessageBox.Show(this, "请先选中一个 SmartArt 图形，再编辑布局、条目或主题色。", "编辑 SmartArt",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SmartLayoutKind layout;
            string items;
            Color accent;
            if (!SmartArtForm.Show(this, el.SmartLayout, string.Join("\n", el.SmartItems.ToArray()), el.SmartAccent,
                out layout, out items, out accent)) return;
            slide.UpdateSelectedSmartArt(layout, items.Split('\n'), accent);
        }

        private void InsertPptTable(SlideEditor slide)
        {
            int rows, cols;
            string[] cells;
            string[] seed = new string[] { "项目", "负责人", "进度", "完成率", "备注", "", "", "", "", "", "", "", "" };
            if (!PptTableForm.Show(this, 4, 3, seed, out rows, out cols, out cells)) return;
            slide.AddTable(rows, cols, cells);
        }

        private void EditPptTable(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Table)
            {
                MessageBox.Show(this, "请先选中一个表格对象，再编辑行列数量与单元格文本。", "编辑表格",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int rows, cols;
            string[] cells;
            var current = new List<string>();
            el.EnsureTable();
            for (int i = 0; i < el.TableCells.Count; i++) current.Add(el.TableCells[i]);
            if (!PptTableForm.Show(this, el.TableRows, el.TableCols, current.ToArray(), out rows, out cols, out cells)) return;
            slide.UpdateSelectedTable(rows, cols, cells);
        }

        private void CropPptImage(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Image)
            {
                MessageBox.Show(this, "请先选中一张图片，再设置裁剪区域。", "图片裁剪",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            float l, t, r, b;
            if (!PptImageCropForm.Show(this, el.CropLeft, el.CropTop, el.CropRight, el.CropBottom, out l, out t, out r, out b)) return;
            if (slide.SetSelectedImageCrop(l, t, r, b))
                _status.Info = "图片已裁剪：左 " + (int)Math.Round(l * 100) + "% / 上 " + (int)Math.Round(t * 100)
                    + "% / 右 " + (int)Math.Round(r * 100) + "% / 下 " + (int)Math.Round(b * 100) + "%";
        }

        private void SetPptImageSize(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Image)
            {
                MessageBox.Show(this, "请先选中一张图片，再修改图片大小。", "图片大小",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            float w, h;
            if (!PptImageSizeForm.Show(this, el.W, el.H, out w, out h)) return;
            if (slide.SetSelectedImageSize(w, h))
                _status.Info = "图片大小已设为 " + (int)Math.Round(w) + " × " + (int)Math.Round(h);
        }

        private void FitPptImage(SlideEditor slide)
        {
            if (slide.FitSelectedImageToSlide())
                _status.Info = "图片已按比例适应幻灯片页面";
            else
                MessageBox.Show(this, "请先选中一张图片，再执行适应页面。", "适应页面",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ResetPptImageCrop(SlideEditor slide)
        {
            if (slide.ResetSelectedImageCrop())
                _status.Info = "图片裁剪已重置";
            else
                MessageBox.Show(this, "请先选中一张图片，再重置裁剪。", "重置裁剪",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ReplacePptImage(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Image)
            {
                MessageBox.Show(this, "请先选中一张图片，再替换图片内容。", "替换图片",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "替换图片";
                dlg.Filter = "图片文件 (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp|所有文件 (*.*)|*.*";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                if (slide.ReplaceSelectedImage(dlg.FileName))
                    _status.Info = "图片已替换，位置、尺寸与裁剪保持不变";
                else
                    MessageBox.Show(this, "无法读取所选图片文件。", "替换图片",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void EditPptImageEffects(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Image)
            {
                MessageBox.Show(this, "请先选中一张图片，再调整图片效果。", "图片效果",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var img = SlideRender.GetCachedImage(el.ImageData);
            if (img == null)
            {
                MessageBox.Show(this, "当前图片数据无法解码。", "图片效果",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            ImageEffectSettings settings;
            if (!PptImageEffectsForm.Show(this, img, ImageEffectSettings.From(el), out settings)) return;
            bool ok = settings.IsDefault ? slide.ResetSelectedImageEffects() : slide.SetSelectedImageEffects(settings);
            if (!ok) return;
            if (settings.IsDefault)
            {
                _status.Info = "图片效果已重置";
                return;
            }
            string summary = "图片效果已应用";
            if (settings.Brightness != 0) summary += " · 亮度 " + (settings.Brightness > 0 ? "+" : "") + settings.Brightness;
            if (settings.Contrast != 0) summary += " · 对比度 " + (settings.Contrast > 0 ? "+" : "") + settings.Contrast;
            if (settings.Transparency != 0) summary += " · 透明度 " + settings.Transparency + "%";
            if (settings.Grayscale) summary += " · 灰度";
            if (settings.BorderWidth > 0) summary += " · 边框 " + settings.BorderWidth + " 磅";
            if (settings.Shadow) summary += " · 外阴影";
            _status.Info = summary;
        }

        private void CompressPptImage(SlideEditor slide)
        {
            var el = slide.SelectedElement;
            if (el == null || el.Kind != ShKind.Image)
            {
                MessageBox.Show(this, "请先选中一张图片，再进行压缩。", "压缩图片",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int before, after;
            if (slide.CompressSelectedImage(1920, 85, out before, out after))
            {
                int pct = before <= 0 ? 0 : (int)Math.Round(100.0 * after / before);
                _status.Info = "图片已压缩：" + (before / 1024) + " KB → " + (after / 1024) + " KB（" + pct + "%）";
            }
            else if (before > 0)
            {
                MessageBox.Show(this, "当前图片已足够小，压缩后体积未下降，未替换原图。", "压缩图片",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show(this, "当前图片无法压缩，请确认图片数据完整。", "压缩图片",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ApplySlideMaster(SlideEditor slide)
        {
            int added = slide.ApplyMasterPlaceholders();
            _status.Info = added > 0 ? "已按母版生成 " + added + " 个占位符对象" : "已同步母版占位符位置与格式";
        }

        private void ShowSlideMaster(SlideEditor slide)
        {
            using (var f = new SlideMasterForm(slide.Master))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                slide.SetMaster(f.Master);
                _status.Info = "母版占位符已更新，可点击「应用母版」同步到当前页";
            }
        }

        private void ShowAnimationTimeline(SlideEditor slide)
        {
            if (slide.CurrentPage.Elements.Count == 0)
            {
                MessageBox.Show(this, "当前页还没有对象，请先插入文本框、图片或图表。", "动画时间轴",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            System.Collections.Generic.List<SlideAnim> anims;
            if (AnimationForm.Show(this, slide.CurrentPage, out anims) != DialogResult.OK) return;
            slide.SetAnimations(anims);
        }

        // ---------------- 新增 Office 命令实现 ----------------

        private void ChooseDocumentFont(DocEditor doc)
        {
            using (var dlg = new FontDialog())
            {
                var style = FontStyle.Regular;
                if (doc.CurrentBold) style |= FontStyle.Bold;
                if (doc.CurrentItalic) style |= FontStyle.Italic;
                if (doc.CurrentUnderline) style |= FontStyle.Underline;
                if (doc.CurrentStrike) style |= FontStyle.Strikeout;
                try { dlg.Font = new Font(doc.CurrentFont, Math.Max(8f, doc.CurrentFontSize), style); }
                catch { dlg.Font = new Font("Microsoft YaHei UI", 11f); }
                dlg.ShowColor = true;
                dlg.Color = doc.CurrentTextColor;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                doc.SetFontFamily(dlg.Font.FontFamily.Name);
                doc.SetFontSize(dlg.Font.SizeInPoints);
                doc.ApplyFontStyle(dlg.Font.Bold, dlg.Font.Italic, dlg.Font.Underline, dlg.Font.Strikeout);
                doc.SetTextColor(dlg.Color);
            }
        }

        private void ChooseDocumentFontSize(DocEditor doc)
        {
            string input;
            if (!PromptForm.Show(this, Lang.S("字号"), Lang.S("输入字号（6 – 96）"),
                doc.CurrentFontSize.ToString("0.#"), Lang.S("段落选中时应用到选区，否则应用到后续输入。"), out input)) return;
            float size;
            if (!float.TryParse(input, System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.CurrentCulture, out size) &&
                !float.TryParse(input, System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture, out size))
            {
                MessageBox.Show(this, Lang.S("请输入有效数字。"), AppInfo.Product,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            doc.SetFontSize(size);
        }

        private void ChooseDocumentColor(DocEditor doc)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                dlg.Color = doc.CurrentTextColor;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                doc.SetTextColor(dlg.Color);
            }
        }

        private void ChooseDocumentHighlight(DocEditor doc)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                dlg.Color = Color.FromArgb(255, 235, 120);
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                doc.SetHighlight(dlg.Color);
            }
        }

        private void ChooseDocumentTable(DocEditor doc)
        {
            string input;
            if (!PromptForm.Show(this, Lang.S("插入表格"), Lang.S("输入行数与列数，例如 3,4"),
                "3,3", Lang.S("行数 1–20，列数 1–10。"), out input)) return;
            string[] parts = input.Replace('，', ',').Replace('x', ',').Replace('X', ',').Replace('×', ',').Split(',');
            int rows, cols;
            if (parts.Length < 2 ||
                !int.TryParse(parts[0].Trim(), out rows) ||
                !int.TryParse(parts[1].Trim(), out cols) ||
                rows < 1 || rows > 20 || cols < 1 || cols > 10)
            {
                MessageBox.Show(this, Lang.S("表格参数无效：行 1–20，列 1–10。"), AppInfo.Product,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            doc.InsertTable(rows, cols);
        }

        private void ChoosePageChrome(DocEditor doc)
        {
            string header, footer;
            bool pageNumbers;
            var sec = doc.ActiveSectionProps;
            int si = doc.ActiveSection;
            if (!PageChromeForm.Show(this, sec.HeaderText, sec.FooterText, sec.PageNumbers,
                out header, out footer, out pageNumbers)) return;
            doc.SetSectionHeaderFooter(si, header, footer, pageNumbers);
        }

        private void ChooseSectionSetup(DocEditor doc)
        {
            using (var f = new DocSectionForm(doc.ActiveSection, doc.SectionCount, doc.ActiveSectionProps))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                doc.SetSectionHeaderFooter(doc.ActiveSection, f.HeaderText, f.FooterText, f.PageNumbers);
                doc.SetSectionLandscape(doc.ActiveSection, f.Landscape);
            }
        }

        private void ChooseDocumentStyle(DocEditor doc)
        {
            using (var f = new DocStyleForm(doc.Styles, doc.ActiveStyleName))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                if (f.SaveDefinition && f.UpdatedStyle != null) doc.UpdateStyle(f.UpdatedStyle);
                else if (f.ApplyRequested && !string.IsNullOrWhiteSpace(f.ApplyName)) doc.ApplyParagraphStyle(f.ApplyName);
            }
        }

        private void ChooseSheetConditional(SheetEditor sheet)
        {
            CondFmtKind kind;
            double v1, v2;
            string text;
            Color color;
            if (!ConditionalForm.Show(this, sheet.SelectionRef, out kind, out v1, out v2, out text, out color)) return;
            if (kind == CondFmtKind.ContainsText && string.IsNullOrWhiteSpace(text)) return;
            sheet.SetConditionalOnSelection(kind, v1, v2, text, color);
        }

        private void ChooseSheetValidation(SheetEditor sheet)
        {
            ValidationKind kind;
            ValidationOp op;
            string value1, value2, options;
            var r = ValidationForm.Show(this, sheet.SelectionRef, sheet.ActiveValidation,
                out kind, out op, out value1, out value2, out options);
            if (r == DialogResult.OK)
                sheet.SetValidationOnSelection(kind, op, value1, value2, options);
            else if (r == DialogResult.Abort)
                sheet.ClearValidationOnSelection();
        }

        private void InsertChart(SheetEditor sheet)
        {
            if (sheet.SelectionRef.IndexOf(':') < 0)
            {
                MessageBox.Show(this, "请先选中包含分类和数值的两列或多行区域，再插入图表。",
                    "插入图表", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SheetChartKind kind;
            string title;
            bool legend;
            if (ChartForm.Show(this, sheet.SelectionRef, SheetChartKind.Column, "NOVA 图表", true, out kind, out title, out legend) != DialogResult.OK)
                return;
            var chart = sheet.AddChart(kind, title);
            if (chart != null) chart.ShowLegend = legend;
            sheet.Invalidate();
        }

        private void EditChart(SheetEditor sheet)
        {
            var chart = sheet.ActiveChart;
            if (chart == null)
            {
                MessageBox.Show(this, "请先在表格中点击选中一个图表，再编辑它的类型或标题。",
                    "编辑图表", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SheetChartKind kind;
            string title;
            bool legend;
            if (ChartForm.Show(this, chart.RangeRef, chart.Kind, chart.Title, chart.ShowLegend, out kind, out title, out legend) != DialogResult.OK)
                return;
            sheet.UpdateActiveChart(kind, title, legend);
        }

        private void InsertPivot(SheetEditor sheet)
        {
            int r1, c1, r2, c2;
            sheet.GetSelection(out r1, out c1, out r2, out c2);
            if (r1 == r2 || c1 == c2)
            {
                MessageBox.Show(this, "请先选中包含表头和数据的矩形区域（至少两列、两行），再插入透视表。",
                    "插入透视表", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SheetPivot cfg;
            if (!PivotForm.Show(this, sheet.CurrentSheet, sheet.Calculator, r1, c1, r2, c2, null, out cfg)) return;
            sheet.AddPivot(cfg);
        }

        private void EditPivot(SheetEditor sheet)
        {
            var p = sheet.ActivePivot;
            if (p == null)
            {
                MessageBox.Show(this, "请先点击选中一个透视表，再编辑字段或汇总方式。",
                    "编辑透视表", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SheetPivot cfg;
            if (!PivotForm.Show(this, sheet.CurrentSheet, sheet.Calculator, p.R1, p.C1, p.R2, p.C2, p, out cfg)) return;
            sheet.UpdateActivePivot(cfg);
        }

        private void ChooseCellComment(SheetEditor sheet)
        {
            string text, author;
            var r = CellCommentForm.Show(this, sheet.SelectionRef, sheet.ActiveComment, sheet.ActiveCommentAuthor, out text, out author);
            if (r == DialogResult.OK) sheet.SetCommentOnSelection(text, author);
            else if (r == DialogResult.Abort) sheet.DeleteCommentOnSelection();
        }

        private void ChooseSheetFilter(SheetEditor sheet)
        {
            int r1, c1, r2, c2;
            sheet.GetSelection(out r1, out c1, out r2, out c2);
            if (r2 - r1 < 1)
            {
                MessageBox.Show(this, "请先选中包含表头的数据区域（至少两行）。", "自动筛选",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int column;
            System.Collections.Generic.List<string> values;
            if (!FilterForm.Show(this, sheet.CurrentSheet, r1, c1, r2, c2, c1, out column, out values)) return;
            sheet.ApplyFilter(column, values);
        }

        private void ChooseSheetFill(SheetEditor sheet)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                dlg.Color = Color.White;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                sheet.SetFillColor(dlg.Color);
            }
        }

        private void ChooseSheetTextColor(SheetEditor sheet)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                dlg.Color = Color.FromArgb(24, 26, 30);
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                sheet.SetTextColor(dlg.Color);
            }
        }

        private void ChooseSlideTextColor(SlideEditor slide)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                slide.SetTextColor(dlg.Color);
            }
        }

        private void ChooseSlideFill(SlideEditor slide)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                slide.SetFillColor(dlg.Color);
            }
        }

        private void ChooseSlideLine(SlideEditor slide)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                slide.SetLineColor(dlg.Color);
            }
        }

        private void ChooseSlideBackground(SlideEditor slide)
        {
            using (var dlg = new ColorDialog())
            {
                dlg.FullOpen = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                slide.SetSlideBackground(dlg.Color);
            }
        }

        private void CycleSlideLayout(SlideEditor slide)
        {
            int next = (slide.CurrentLayoutHint + 1) % 4;
            slide.ApplyLayout(next);
            _status.Info = Lang.S("已应用版式：") + SlideEditor.LayoutNames[next];
            _status.Invalidate();
        }

        private void RenameWorksheet(SheetEditor sheet)
        {
            string name;
            if (!PromptForm.Show(this, Lang.S("重命名工作表"), Lang.S("输入新的工作表名称"),
                sheet.CurrentSheetName, Lang.S("名称不能与现有工作表重复。"), out name)) return;
            if (!sheet.RenameWorksheet(name))
                MessageBox.Show(this, Lang.S("名称无效或与现有工作表重复。"), AppInfo.Product,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void DeleteWorksheet(SheetEditor sheet)
        {
            if (sheet.WorksheetCount <= 1)
            {
                MessageBox.Show(this, Lang.S("工作簿至少需要保留一个工作表。"), AppInfo.Product,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (MessageBox.Show(this, Lang.F("确定删除工作表「{0}」及其内容吗？", sheet.CurrentSheetName),
                AppInfo.Product, MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            sheet.DeleteWorksheet();
        }

        private void ShowSortFailure()
        {
            MessageBox.Show(this, Lang.S("无法排序：选区包含合并单元格、公式，或数据范围不足。请选择不含公式的数据区域。"),
                AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ShowNoObjectClipboard()
        {
            MessageBox.Show(this, Lang.S("剪贴板中没有已复制的对象。请先使用“复制对象”。"),
                AppInfo.Product, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ShowDocumentStats(DocEditor doc)
        {
            int tables = 0;
            foreach (var p in doc.Model.Paras) if (p.Table != null) tables++;
            MessageBox.Show(this,
                Lang.F("字符数（不计空白）：{0}\n段落数：{1}\n表格数：{2}\n页数：{3}",
                    doc.Model.CharCount, doc.Model.Paras.Count, tables, doc.PageCount),
                Lang.S("字数统计"), MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ShowFindDialog(bool replace)
        {
            if (_active < 0) return;
            var f = new FindReplaceForm(replace);
            var doc = _editors[_active] as DocEditor;
            var sheet = _editors[_active] as SheetEditor;
            var slide = _editors[_active] as SlideEditor;
            var notes = _editors[_active] as Notes.NotesEditor;
            if (notes != null)
            {
                f.FindNextHandler = notes.FindNext;
                f.ReplaceOneHandler = notes.ReplaceCurrent;
                f.ReplaceAllHandler = notes.ReplaceAll;
            }
            else if (doc != null)
            {
                f.FindNextHandler = doc.FindNext;
                f.ReplaceOneHandler = doc.ReplaceCurrent;
                f.ReplaceAllHandler = doc.ReplaceAll;
            }
            else if (sheet != null)
            {
                f.FindNextHandler = sheet.FindNext;
                f.ReplaceOneHandler = sheet.ReplaceCurrent;
                f.ReplaceAllHandler = sheet.ReplaceAll;
            }
            else if (slide != null)
            {
                f.FindNextHandler = slide.FindNext;
                f.ReplaceOneHandler = slide.ReplaceCurrent;
                f.ReplaceAllHandler = slide.ReplaceAll;
            }
            else return;
            f.ShowDialog(this);
        }

        private List<Bitmap> RenderActivePages(float scale)
        {
            if (_active < 0) return new List<Bitmap>();
            var doc = _editors[_active] as DocEditor;
            if (doc != null) return DocPrinter.RenderPages(doc.Model, scale);
            var sheet = _editors[_active] as SheetEditor;
            if (sheet != null) return SheetPrinter.RenderPages(sheet.Workbook, scale);
            var slide = _editors[_active] as SlideEditor;
            if (slide != null) return SlidePrinter.RenderPages(slide.Deck, scale);
            var pub = _editors[_active] as Publishing.PubEditor;
            if (pub != null) return pub.RenderPages(scale);
            return new List<Bitmap>();
        }

        private List<SizeF> ActivePageSizes(int count)
        {
            var list = new List<SizeF>();
            var kind = _active >= 0 ? _editors[_active].Kind : EditorKind.Doc;
            SizeF pt = kind == EditorKind.Sheet ? new SizeF(842f, 595f)
                : (kind == EditorKind.Slide ? new SizeF(960f, 540f) : new SizeF(595f, 842f));
            for (int i = 0; i < count; i++) list.Add(pt);
            return list;
        }

        private void PrintActive()
        {
            if (_active < 0) return;
            List<Bitmap> pages = null;
            try
            {
                pages = RenderActivePages(1.5f);
                bool landscape = _editors[_active].Kind == EditorKind.Sheet || _editors[_active].Kind == EditorKind.Slide;
                PrintService.Preview(this, pages, _titles[_active], landscape);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, Lang.S("打印预览失败：") + "\r\n" + ex.Message, AppInfo.Product,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                if (pages != null) foreach (var b in pages) try { b.Dispose(); } catch { }
            }
        }

        private void ExportPdfActive()
        {
            if (_active < 0) return;
            string name = _titles[_active];
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = Lang.S("导出 PDF");
                dlg.Filter = "PDF (*.pdf)|*.pdf";
                dlg.FileName = name + ".pdf";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                List<Bitmap> pages = null;
                try
                {
                    pages = RenderActivePages(2f);
                    if (pages.Count == 0) return;
                    PdfExport.Save(dlg.FileName, pages, ActivePageSizes(pages.Count), _titles[_active]);
                    _status.Info = Lang.S("已导出 PDF：") + dlg.FileName;
                    _status.Invalidate();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, Lang.S("导出 PDF 失败：") + "\r\n" + ex.Message, AppInfo.Product,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                finally
                {
                    if (pages != null) foreach (var b in pages) try { b.Dispose(); } catch { }
                }
            }
        }

        // ---------------- 快捷键 ----------------

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            var key = keyData & Keys.KeyCode;
            bool ctrl = (keyData & Keys.Control) == Keys.Control;
            bool shift = (keyData & Keys.Shift) == Keys.Shift;
            bool alt = (keyData & Keys.Alt) == Keys.Alt;

            if (ctrl && key == Keys.K) { ShowCommandPalette(); return true; }
            if (ctrl && shift && key == Keys.T) { OpenTemplateLibrary(); return true; }
            if (ctrl && shift && key == Keys.A) { OpenAiStudio(); return true; }
            if (ctrl && shift && key == Keys.H) { OpenAbout(); return true; }

            if (ctrl && alt && (key == Keys.Oemplus || key == Keys.Add)) { ChangeUiScale(10); return true; }
            if (ctrl && alt && (key == Keys.OemMinus || key == Keys.Subtract)) { ChangeUiScale(-10); return true; }
            if (ctrl && alt && (key == Keys.D0 || key == Keys.NumPad0)) { UiScale.Set(1.0f); ApplyUiScale(); return true; }

            if (ctrl && !alt && _active >= 0)
            {
                if (key == Keys.Oemplus || key == Keys.Add) { _editors[_active].ZoomIn(); return true; }
                if (key == Keys.OemMinus || key == Keys.Subtract) { _editors[_active].ZoomOut(); return true; }
                if (key == Keys.D0 || key == Keys.NumPad0) { _editors[_active].ResetZoom(); return true; }

                var de = _editors[_active] as DocEditor;
                if (de != null)
                {
                    if (key == Keys.B) { de.ToggleBold(); return true; }
                    if (key == Keys.I) { de.ToggleItalic(); return true; }
                    if (key == Keys.U) { de.ToggleUnderline(); return true; }
                }
            }

            if (ctrl && key == Keys.N) { NewDocument(ActiveKind == EditorKind.None ? EditorKind.Doc : ActiveKind); return true; }
            if (ctrl && key == Keys.O) { OpenDialog(); return true; }
            if (ctrl && key == Keys.S) { if (shift) SaveEditorAs(_active); else if (_active >= 0) SaveEditor(_active); return true; }
            if (ctrl && key == Keys.W) { if (_active >= 0) CloseTab(_active); return true; }
            if (ctrl && key == Keys.Z) { if (_active >= 0) _editors[_active].Undo(); return true; }
            if (ctrl && key == Keys.Y) { if (_active >= 0) _editors[_active].Redo(); return true; }
            if (ctrl && key == Keys.F) { ShowFindDialog(false); return true; }
            if (ctrl && key == Keys.H) { ShowFindDialog(true); return true; }
            if (ctrl && key == Keys.P && _active >= 0) { PrintActive(); return true; }

            if (key == Keys.F5 && _active >= 0)
            {
                var se = _editors[_active] as SlideEditor;
                if (se != null)
                {
                    if (shift) se.PresentCurrent(); else se.PresentFromStart();
                    return true;
                }
            }

            if (key == Keys.Escape && _flyout.Visible) { _flyout.Visible = false; return true; }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        // ---------------- 拖拽打开 ----------------

        protected override void OnDragEnter(DragEventArgs e)
        {
            base.OnDragEnter(e);
            e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        }

        protected override void OnDragDrop(DragEventArgs e)
        {
            base.OnDragDrop(e);
            var files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files != null && files.Length > 0) OpenFileSafe(files[0]);
        }
    }
}



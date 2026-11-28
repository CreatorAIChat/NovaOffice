using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    public class CommandDef
    {
        public string Id;
        public string Label;
        public string Group;
        public string Shortcut;
        public string Keywords;

        public CommandDef(string id, string label, string group, string shortcut = "", string keywords = "")
        {
            Id = id; Label = Lang.S(label); Group = Lang.S(group); Shortcut = shortcut; Keywords = keywords;
        }
    }

    /// <summary>
    /// Ctrl+K 快捷命令面板：键盘优先、即时过滤、回车执行。
    /// 纯 GDI+ 绘制，不依赖第三方控件。
    /// </summary>
    public class CommandPalette : Form
    {
        private readonly CueTextBox _search;
        private readonly List<CommandDef> _all;
        private readonly List<CommandDef> _hits = new List<CommandDef>();
        private int _selected;
        private int _scroll;
        private int _hover = -1;
        private Rectangle _panel;
        private Rectangle _inputRect;
        private Rectangle _listRect;
        private Rectangle _closeRect;

        public string Result { get; private set; }

        private CommandPalette(List<CommandDef> commands)
        {
            _all = commands ?? new List<CommandDef>();
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            KeyPreview = true;
            DoubleBuffered = true;
            BackColor = Theme.Paper;
            Width = UiScale.I(660);
            Height = UiScale.I(486);
            var wa = Screen.PrimaryScreen.WorkingArea;
            Width = Math.Min(Width, wa.Width - UiScale.I(24));
            Height = Math.Min(Height, wa.Height - UiScale.I(40));
            MinimumSize = new Size(Math.Min(560, Width), Math.Min(360, Height));
            Text = Lang.S("NOVA 命令面板");
            Font = UiScale.UiFont(9f);

            _search = new CueTextBox
            {
                BackColor = Color.White,
                ForeColor = Theme.Text,
                Font = UiScale.UiFont(12f),
                Cue = Lang.S("搜索命令，例如：保存 / 表格 / 缩放 / 模板"),
                Text = ""
            };
            _search.TextChanged += delegate { Rebuild(); };
            _search.KeyDown += SearchKeyDown;
            Controls.Add(_search);

            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            Rebuild();
        }

        public static string Show(IWin32Window owner, List<CommandDef> commands)
        {
            using (var f = new CommandPalette(commands))
            {
                f.ShowDialog(owner);
                return f.Result;
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            LayoutControls();
            if (Owner != null)
                Location = new Point(Owner.Left + (Owner.Width - Width) / 2, Owner.Top + UiScale.I(96));
            _search.Focus();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutControls();
            Invalidate();
        }

        private void LayoutControls()
        {
            if (_search == null) return;
            int pad = UiScale.I(16);
            _panel = new Rectangle(pad, pad, Width - pad * 2, Height - pad * 2);
            _closeRect = new Rectangle(Width - pad - UiScale.I(40), pad, UiScale.I(40), UiScale.I(38));
            _inputRect = new Rectangle(_panel.X + UiScale.I(24), _panel.Y + UiScale.I(18),
                _panel.Width - UiScale.I(86), UiScale.I(38));
            _search.SetBounds(_inputRect.X + UiScale.I(44), _inputRect.Y + UiScale.I(9),
                _inputRect.Width - UiScale.I(56), UiScale.I(22));
            _listRect = new Rectangle(_panel.X + UiScale.I(12), _inputRect.Bottom + UiScale.I(14),
                _panel.Width - UiScale.I(24), _panel.Bottom - _inputRect.Bottom - UiScale.I(26));
        }

        private int VisibleRows
        {
            get { return Math.Max(1, (_listRect.Height - UiScale.I(8)) / UiScale.I(46)); }
        }

        private void Rebuild()
        {
            string q = (_search == null ? "" : _search.Text).Trim();
            _hits.Clear();
            foreach (var c in _all)
            {
                if (q.Length == 0 || Match(c, q)) _hits.Add(c);
                if (_hits.Count >= 40) break;
            }
            _selected = 0;
            _scroll = 0;
            _hover = -1;
            Invalidate();
        }

        private static bool Match(CommandDef c, string q)
        {
            string hay = (c.Label + " " + c.Group + " " + c.Id + " " + c.Keywords + " " + c.Shortcut).ToLowerInvariant();
            string needle = q.ToLowerInvariant();
            foreach (string part in needle.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                if (!hay.Contains(part)) return false;
            return true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Theme.Paper);

            Theme.Shadow(g, _panel, UiScale.I(14), UiScale.I(12), 54);
            Theme.FillRound(g, _panel, UiScale.I(14), Color.White);
            Theme.DrawRound(g, _panel, UiScale.I(14), Theme.Line, 1);

            // 顶部黑色输入区
            var header = new Rectangle(_panel.X, _panel.Y, _panel.Width, UiScale.I(72));
            Theme.FillRound(g, header, UiScale.I(14), Theme.Ink);
            using (var b = new SolidBrush(Theme.Ink))
                g.FillRectangle(b, header.X, header.Bottom - UiScale.I(16), header.Width, UiScale.I(16));
            using (var b = new SolidBrush(Theme.Accent))
                g.FillRectangle(b, header.X + UiScale.I(24), _inputRect.Y + UiScale.I(16), UiScale.I(3), UiScale.I(18));

            Theme.UiText(g, "⌘", UiScale.NumFont(15f, FontStyle.Bold), Theme.Accent,
                new Rectangle(_inputRect.X + UiScale.I(10), _inputRect.Y, UiScale.I(30), _inputRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            if (_hover == -2)
                using (var b = new SolidBrush(Theme.Warn)) g.FillRectangle(b, _closeRect);
            using (var p = new Pen(Color.White, 1.2f))
            {
                float cx = _closeRect.X + _closeRect.Width / 2f, cy = _closeRect.Y + _closeRect.Height / 2f;
                float d = UiScale.F(6);
                g.DrawLine(p, cx - d, cy - d, cx + d, cy + d);
                g.DrawLine(p, cx + d, cy - d, cx - d, cy + d);
            }

            // 结果
            int rowH = UiScale.I(46);
            int visible = VisibleRows;
            int count = Math.Max(0, Math.Min(_hits.Count - _scroll, visible));
            if (_hits.Count == 0)
            {
                Theme.UiText(g, Lang.S("没有匹配的命令"), UiScale.UiFont(10f, FontStyle.Bold), Theme.Muted,
                    new Rectangle(_listRect.X + UiScale.I(16), _listRect.Y + UiScale.I(20), _listRect.Width - UiScale.I(32), UiScale.I(24)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, Lang.S("试试更短的关键词，或直接按 Esc 返回编辑器。"), UiScale.UiFont(8.5f), Theme.Muted,
                    new Rectangle(_listRect.X + UiScale.I(16), _listRect.Y + UiScale.I(46), _listRect.Width - UiScale.I(32), UiScale.I(22)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            }
            else
            {
                var oldClip = g.Clip;
                g.SetClip(_listRect);
                for (int i = 0; i < count; i++)
                {
                    int idx = _scroll + i;
                    var c = _hits[idx];
                    var row = new Rectangle(_listRect.X, _listRect.Y + i * rowH, _listRect.Width, rowH - UiScale.I(2));
                    bool selected = idx == _selected;
                    if (selected)
                        Theme.FillRound(g, new RectangleF(row.X + UiScale.I(6), row.Y + UiScale.I(2), row.Width - UiScale.I(12), row.Height - UiScale.I(4)),
                            UiScale.I(8), Theme.AccentSoft);
                    else if (idx == _hover)
                        Theme.FillRound(g, new RectangleF(row.X + UiScale.I(6), row.Y + UiScale.I(2), row.Width - UiScale.I(12), row.Height - UiScale.I(4)),
                            UiScale.I(8), Theme.Hover);

                    if (selected)
                        using (var b = new SolidBrush(Theme.Accent))
                            g.FillRectangle(b, row.X + UiScale.I(8), row.Y + UiScale.I(8), UiScale.I(3), row.Height - UiScale.I(16));

                    int groupW = UiScale.I(72);
                    Theme.UiText(g, c.Group, UiScale.UiFont(7.5f, FontStyle.Bold), selected ? Theme.AccentDark : Theme.Muted,
                        new Rectangle(row.X + UiScale.I(18), row.Y, groupW, row.Height),
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                    Theme.UiText(g, c.Label, UiScale.UiFont(10f, selected ? FontStyle.Bold : FontStyle.Regular), Theme.Text,
                        new Rectangle(row.X + UiScale.I(96), row.Y, row.Width - UiScale.I(250), row.Height),
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                    if (!string.IsNullOrEmpty(c.Shortcut))
                        Theme.UiText(g, c.Shortcut, UiScale.NumFont(7.8f), Theme.Muted,
                            new Rectangle(row.Right - UiScale.I(176), row.Y, UiScale.I(116), row.Height),
                            TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

                    if (selected)
                        Icons.Draw(g, "next", new RectangleF(row.Right - UiScale.I(24), row.Y + (row.Height - UiScale.I(14)) / 2f,
                            UiScale.I(14), UiScale.I(14)), Theme.AccentDark);
                }
                g.Clip = oldClip;
            }

            string hint = Lang.S("↑↓ 选择    Enter 执行    Esc 关闭");
            if (_hits.Count > visible)
                hint = Lang.S("共 ") + _hits.Count + Lang.S(" 条 · ") + Lang.S("滚轮或 ↑↓ 查看更多") + "    " + hint;
            Theme.UiText(g, hint, UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(_listRect.X + UiScale.I(16), _panel.Bottom - UiScale.I(26), _listRect.Width - UiScale.I(32), UiScale.I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        private void MoveSelection(int d)
        {
            if (_hits.Count == 0) return;
            _selected = Math.Max(0, Math.Min(_hits.Count - 1, _selected + d));
            int visible = VisibleRows;
            if (_selected < _scroll) _scroll = _selected;
            else if (_selected >= _scroll + visible) _scroll = _selected - visible + 1;
            Invalidate();
        }

        private void ExecuteHit()
        {
            if (_hits.Count == 0) return;
            if (_selected < 0 || _selected >= _hits.Count) return;
            Result = _hits[_selected].Id;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void SearchKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down) { MoveSelection(1); e.SuppressKeyPress = true; return; }
            if (e.KeyCode == Keys.Up) { MoveSelection(-1); e.SuppressKeyPress = true; return; }
            if (e.KeyCode == Keys.Enter) { ExecuteHit(); e.SuppressKeyPress = true; return; }
            if (e.KeyCode == Keys.Escape) { Close(); e.SuppressKeyPress = true; return; }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Down) { MoveSelection(1); return true; }
            if (keyData == Keys.Up) { MoveSelection(-1); return true; }
            if (keyData == Keys.Enter) { ExecuteHit(); return true; }
            if (keyData == Keys.Escape) { Close(); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if (_hits.Count <= VisibleRows) return;
            _scroll = Math.Max(0, Math.Min(_hits.Count - VisibleRows, _scroll + (e.Delta > 0 ? -1 : 1)));
            if (_selected < _scroll) _selected = _scroll;
            if (_selected >= _scroll + VisibleRows) _selected = _scroll + VisibleRows - 1;
            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hover = -1;
            if (_closeRect.Contains(e.Location)) hover = -2;
            int rowH = UiScale.I(46);
            if (_listRect.Contains(e.Location))
            {
                int idx = _scroll + (e.Y - _listRect.Y) / rowH;
                if (idx >= _scroll && idx < _scroll + VisibleRows && idx < _hits.Count) hover = idx;
            }
            if (hover != _hover)
            {
                _hover = hover;
                if (hover >= 0)
                {
                    _selected = hover;
                    Invalidate();
                }
                Cursor = hover >= 0 || hover == -2 ? Cursors.Hand : Cursors.IBeam;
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
            if (_closeRect.Contains(e.Location)) { Close(); return; }
            int rowH = UiScale.I(46);
            if (_listRect.Contains(e.Location))
            {
                int idx = _scroll + (e.Y - _listRect.Y) / rowH;
                if (idx >= _scroll && idx < _scroll + VisibleRows && idx < _hits.Count)
                {
                    _selected = idx;
                    ExecuteHit();
                    return;
                }
            }
            if (e.Y < _panel.Y + UiScale.I(72))
            {
                ReleaseCapture();
                SendMessage(Handle, 0xA1, 0x2, 0);
                _search.Focus();
            }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // 双缓冲下由 OnPaint 全量绘制
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);
    }
}



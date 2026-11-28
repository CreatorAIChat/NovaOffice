using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>NOVA 统一对话框外壳：深色标题栏、薄荷强调、白色内容区和扁平按钮。</summary>
    public class NovaDialogForm : Form
    {
        private static readonly int BaseHeaderH = 44;
        private int _headerH;
        private readonly Size _logicalBody;
        private readonly Size _logicalMinBody;
        private readonly Button _close;
        private readonly Panel _grip;
        private readonly bool _resizable;
        private bool _themed;
        private bool _contentsScaled;

        protected Panel Body { get; private set; }

        /// <summary>内容区只读入口，供统一消息框等外部组件放置控件。</summary>
        public Panel Content { get { return Body; } }

        public NovaDialogForm(string title, Size bodySize)
            : this(title, bodySize, false, Size.Empty)
        {
        }

        public NovaDialogForm(string title, Size bodySize, bool resizable, Size minBodySize)
        {
            _resizable = resizable;
            _logicalBody = bodySize;
            _logicalMinBody = minBodySize;
            _headerH = BaseHeaderH;
            Text = title;
            KeyPreview = true;
            DoubleBuffered = true;
            FormBorderStyle = FormBorderStyle.None;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Theme.Panel;
            Font = UiScale.UiFont(9.5f);
            ClientSize = new Size(bodySize.Width + 2, bodySize.Height + _headerH + 2);
            if (_resizable && minBodySize.Width > 0 && minBodySize.Height > 0)
                MinimumSize = new Size(minBodySize.Width + 2, minBodySize.Height + _headerH + 2);

            Body = new Panel
            {
                Location = new Point(1, _headerH + 1),
                Size = bodySize,
                BackColor = Color.White,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom
            };
            Controls.Add(Body);

            _close = new Button
            {
                Text = "×",
                Location = new Point(ClientSize.Width - _headerH, 0),
                Size = new Size(_headerH, _headerH),
                FlatStyle = FlatStyle.Flat,
                BackColor = Theme.Ink,
                ForeColor = Color.White,
                Font = UiScale.UiFont(14f),
                TabStop = false,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            _close.FlatAppearance.BorderSize = 0;
            _close.FlatAppearance.MouseOverBackColor = Theme.Warn;
            _close.FlatAppearance.MouseDownBackColor = Color.FromArgb(176, 42, 48);
            _close.Click += delegate { Close(); };
            Controls.Add(_close);
            _close.BringToFront();

            if (_resizable)
            {
                _grip = new Panel
                {
                    Location = new Point(bodySize.Width - 14, bodySize.Height - 14),
                    Size = new Size(14, 14),
                    BackColor = Color.White,
                    Cursor = Cursors.SizeNWSE,
                    Anchor = AnchorStyles.Bottom | AnchorStyles.Right
                };
                _grip.Paint += delegate(object s, PaintEventArgs pe)
                {
                    int w = _grip.Width;
                    using (var p = new Pen(Theme.Line2)) pe.Graphics.DrawLine(p, w - 2, UiScale.I(4), UiScale.I(4), w - 2);
                    using (var p = new Pen(Theme.Muted)) pe.Graphics.DrawLine(p, w - 2, UiScale.I(8), UiScale.I(8), w - 2);
                };
                _grip.MouseDown += delegate
                {
                    ReleaseCapture();
                    SendMessage(Handle, 0xA1, 0x11, 0);
                };
                Body.Controls.Add(_grip);
                _grip.BringToFront();
            }

            MouseDown += delegate(object s, MouseEventArgs e)
            {
                if (e.Button != MouseButtons.Left || e.Y > _headerH) return;
                ReleaseCapture();
                SendMessage(Handle, 0xA1, 0x2, 0);
            };
        }

        protected override void SetVisibleCore(bool value)
        {
            if (value)
            {
                ScaleContents();
                EnsureTheme();
            }
            base.SetVisibleCore(value);
        }

        private void ScaleContents()
        {
            if (_contentsScaled) return;
            _contentsScaled = true;
            float f = UiScale.Factor;
            if (Math.Abs(f - 1f) < 0.002f) return;

            var scaledBody = new Size(UiScale.I(_logicalBody.Width), UiScale.I(_logicalBody.Height));
            var anchors = new System.Collections.Generic.Dictionary<Control, AnchorStyles>();
            CollectAnchors(Body, anchors);
            anchors[Body] = Body.Anchor;
            anchors[_close] = _close.Anchor;
            Body.Anchor = AnchorStyles.None;
            _close.Anchor = AnchorStyles.None;

            Body.SuspendLayout();
            _headerH = UiScale.I(BaseHeaderH);
            ClientSize = new Size(scaledBody.Width + 2, scaledBody.Height + _headerH + 2);
            Body.Bounds = new Rectangle(1, _headerH + 1, scaledBody.Width, scaledBody.Height);
            ScaleTree(Body, f);
            _close.Location = new Point(ClientSize.Width - _headerH, 0);
            _close.Size = new Size(_headerH, _headerH);
            if (_grip != null)
            {
                _grip.Location = new Point(scaledBody.Width - UiScale.I(14), scaledBody.Height - UiScale.I(14));
                _grip.Size = new Size(UiScale.I(14), UiScale.I(14));
            }
            Body.ResumeLayout(false);

            Body.Anchor = anchors[Body];
            _close.Anchor = anchors[_close];
            RestoreAnchors(Body, anchors);

            if (_resizable && _logicalMinBody.Width > 0 && _logicalMinBody.Height > 0)
                MinimumSize = new Size(UiScale.I(_logicalMinBody.Width) + 2, UiScale.I(_logicalMinBody.Height) + _headerH + 2);

            Body.PerformLayout();
        }

        private static void CollectAnchors(Control parent, System.Collections.Generic.Dictionary<Control, AnchorStyles> map)
        {
            foreach (Control c in parent.Controls)
            {
                map[c] = c.Anchor;
                CollectAnchors(c, map);
            }
        }

        private void RestoreAnchors(Control parent, System.Collections.Generic.Dictionary<Control, AnchorStyles> map)
        {
            foreach (Control c in parent.Controls)
            {
                AnchorStyles a;
                if (map.TryGetValue(c, out a)) c.Anchor = a;
                RestoreAnchors(c, map);
            }
        }

        private static int S(int value, float f)
        {
            return (int)Math.Round(value * f);
        }

        private void ScaleTree(Control parent, float f)
        {
            parent.SuspendLayout();
            foreach (Control c in parent.Controls)
            {
                if (c == _grip) continue;
                c.SuspendLayout();
                var b = c.Bounds;
                c.Bounds = new Rectangle(S(b.X, f), S(b.Y, f), S(b.Width, f), S(b.Height, f));
                if (c is DataGridView)
                {
                    var g = (DataGridView)c;
                    if (g.ColumnHeadersHeight > 0) g.ColumnHeadersHeight = S(g.ColumnHeadersHeight, f);
                    if (g.RowTemplate.Height > 0) g.RowTemplate.Height = S(g.RowTemplate.Height, f);
                    foreach (DataGridViewRow row in g.Rows) row.Height = S(row.Height, f);
                }
                ScaleTree(c, f);
                c.ResumeLayout(false);
            }
            parent.ResumeLayout(false);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            EnsureTheme();
            if (_grip != null) _grip.BringToFront();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            EnsureTheme();
            if (_grip != null) _grip.BringToFront();
        }

        private void EnsureTheme()
        {
            if (_themed || Body == null || Body.Controls.Count == 0) return;
            _themed = true;
            ThemeTree(Body);
        }

        private static readonly string[] PrimaryLabels =
            { "确定", "保存", "应用", "插入", "创建", "应用验证", "保存批注", "保存时间轴", "保存备注",
              "添加批注（锚定选区）", "应用样式", "保存定义", "查找下一个", "发送" };

        private void ThemeTree(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                if (c is Button && c != _close) ThemeButton((Button)c);
                else if (c is TextBox)
                {
                    var t = (TextBox)c;
                    t.BorderStyle = BorderStyle.FixedSingle;
                    t.BackColor = Color.White;
                    t.ForeColor = Theme.Text;
                }
                else if (c is ComboBox)
                {
                    var cb = (ComboBox)c;
                    cb.FlatStyle = FlatStyle.Flat;
                    cb.BackColor = Color.White;
                    cb.ForeColor = Theme.Text;
                }
                else if (c is NumericUpDown)
                {
                    var n = (NumericUpDown)c;
                    n.BorderStyle = BorderStyle.FixedSingle;
                    n.BackColor = Color.White;
                    n.ForeColor = Theme.Text;
                }
                else if (c is ListBox)
                {
                    var l = (ListBox)c;
                    l.BorderStyle = BorderStyle.FixedSingle;
                    l.BackColor = Color.White;
                    l.ForeColor = Theme.Text;
                    l.IntegralHeight = false;
                    if (!(l is CheckedListBox))
                    {
                        l.DrawMode = DrawMode.OwnerDrawFixed;
                        l.ItemHeight = UiScale.I(22);
                        l.DrawItem += delegate(object s, DrawItemEventArgs de)
                        {
                            if (de.Index < 0 || de.Index >= l.Items.Count) return;
                            using (var fill = new SolidBrush((de.State & DrawItemState.Selected) != 0 ? Theme.Sel : Color.White))
                                de.Graphics.FillRectangle(fill, de.Bounds);
                            TextRenderer.DrawText(de.Graphics, Convert.ToString(l.Items[de.Index]), l.Font,
                                new Rectangle(de.Bounds.X + 6, de.Bounds.Y, de.Bounds.Width - 8, de.Bounds.Height),
                                Theme.Text, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
                        };
                    }
                }
                else if (c is CheckBox || c is RadioButton)
                {
                    ((ButtonBase)c).FlatStyle = FlatStyle.Flat;
                    c.BackColor = Color.Transparent;
                    c.ForeColor = Theme.Text;
                }
                else if (c is DataGridView)
                {
                    var g = (DataGridView)c;
                    g.BorderStyle = BorderStyle.FixedSingle;
                    g.BackgroundColor = Color.White;
                    g.GridColor = Theme.Line2;
                    g.EnableHeadersVisualStyles = false;
                    g.ColumnHeadersDefaultCellStyle.BackColor = Theme.Ink;
                    g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
                    g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Theme.Ink;
                    g.DefaultCellStyle.BackColor = Color.White;
                    g.DefaultCellStyle.ForeColor = Theme.Text;
                    g.DefaultCellStyle.SelectionBackColor = Theme.Sel;
                    g.DefaultCellStyle.SelectionForeColor = Theme.Text;
                }
                ThemeTree(c);
            }
        }

        private static void ThemeButton(Button b)
        {
            bool custom = b.BackColor != SystemColors.Control && b.BackColor != Color.Transparent && b.BackColor != Color.White;
            b.FlatStyle = FlatStyle.Flat;
            b.UseVisualStyleBackColor = false;
            b.Font = UiScale.UiFont(9.5f);
            if (custom)
            {
                int lum = (b.BackColor.R * 299 + b.BackColor.G * 587 + b.BackColor.B * 114) / 1000;
                b.ForeColor = lum < 128 ? Color.White : Theme.Ink;
                b.FlatAppearance.BorderSize = 1;
                b.FlatAppearance.BorderColor = Theme.Line2;
                b.FlatAppearance.MouseOverBackColor = b.BackColor;
                b.FlatAppearance.MouseDownBackColor = b.BackColor;
                return;
            }
            bool primary = false;
            foreach (string s in PrimaryLabels) if (b.Text == s) { primary = true; break; }
            if (primary)
            {
                b.BackColor = Theme.Accent;
                b.ForeColor = Color.White;
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = Theme.AccentDark;
                b.FlatAppearance.MouseDownBackColor = Color.FromArgb(0, 148, 112);
            }
            else
            {
                b.BackColor = Color.White;
                b.ForeColor = Theme.Text;
                b.FlatAppearance.BorderSize = 1;
                b.FlatAppearance.BorderColor = Theme.Line2;
                b.FlatAppearance.MouseOverBackColor = Theme.Hover;
                b.FlatAppearance.MouseDownBackColor = Theme.Sel;
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            EnsureTheme();
            var g = e.Graphics;
            g.Clear(Theme.Panel);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var p = new Pen(Theme.Line2)) g.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
            using (var b = new SolidBrush(Theme.Ink)) g.FillRectangle(b, 1, 1, Width - 2, _headerH);
            using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, UiScale.I(16), UiScale.I(14), UiScale.I(3), UiScale.I(16));
            g.DrawString(Text, UiScale.UiFont(11.5f, FontStyle.Bold), Brushes.White, UiScale.I(28), UiScale.I(11));
            if (!string.Equals(Text, AppInfo.Product, StringComparison.Ordinal))
                using (var b = new SolidBrush(Color.FromArgb(132, 139, 149)))
                    g.DrawString("NOVA OFFICE", UiScale.UiFont(7.5f, FontStyle.Bold), b,
                        Width - _headerH - UiScale.I(92), UiScale.I(17));
            base.OnPaint(e);
        }

        public Button PrimaryButton(string text)
        {
            var b = new Button
            {
                Text = text, Size = new Size(88, 32), FlatStyle = FlatStyle.Flat,
                BackColor = Theme.Accent, ForeColor = Color.White,
                Font = UiScale.UiFont(9.5f), UseVisualStyleBackColor = false
            };
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = Theme.AccentDark;
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(0, 148, 112);
            return b;
        }

        public Button SecondaryButton(string text)
        {
            var b = new Button
            {
                Text = text, Size = new Size(88, 32), FlatStyle = FlatStyle.Flat,
                BackColor = Color.White, ForeColor = Theme.Text,
                Font = UiScale.UiFont(9.5f), UseVisualStyleBackColor = false
            };
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = Theme.Line2;
            b.FlatAppearance.MouseOverBackColor = Theme.Hover;
            b.FlatAppearance.MouseDownBackColor = Theme.Sel;
            return b;
        }

        protected override void WndProc(ref Message m)
        {
            if (_resizable && m.Msg == 0x84 && WindowState == FormWindowState.Normal)
            {
                int lp = m.LParam.ToInt32();
                var p = PointToClient(new Point((short)(lp & 0xFFFF), (short)((lp >> 16) & 0xFFFF)));
                int edge = UiScale.I(6);
                bool left = p.X <= edge, right = p.X >= ClientSize.Width - edge;
                bool top = p.Y <= edge, bottom = p.Y >= ClientSize.Height - edge;
                int hit = 0;
                if (top && left) hit = 13;
                else if (top && right) hit = 14;
                else if (bottom && left) hit = 16;
                else if (bottom && right) hit = 17;
                else if (left) hit = 10;
                else if (right) hit = 11;
                else if (top) hit = 12;
                else if (bottom) hit = 15;
                if (hit != 0)
                {
                    m.Result = (IntPtr)hit;
                    return;
                }
            }
            base.WndProc(ref m);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ClassStyle |= 0x20000;
                return cp;
            }
        }

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);
    }

    /// <summary>薄荷色扁平滑块，替代系统蓝色 TrackBar。</summary>
    public class NovaTrackBar : Control
    {
        private int _min;
        private int _max = 100;
        private int _value;
        private int _smallChange = 5;

        public event EventHandler ValueChanged;

        public NovaTrackBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            Height = 28;
            TabStop = true;
            BackColor = Color.White;
            Cursor = Cursors.Hand;
        }

        public int Minimum { get { return _min; } set { _min = value; if (_max < _min) _max = _min; Value = _value; } }
        public int Maximum { get { return _max; } set { _max = value; if (_min > _max) _min = _max; Value = _value; } }
        public int SmallChange { get { return _smallChange; } set { _smallChange = Math.Max(1, value); } }

        public int Value
        {
            get { return _value; }
            set
            {
                int v = Math.Max(_min, Math.Min(_max, value));
                if (v == _value) return;
                _value = v;
                Invalidate();
                if (ValueChanged != null) ValueChanged(this, EventArgs.Empty);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackColor);
            int x1 = 8, x2 = Math.Max(x1 + 2, Width - 8);
            int cy = Height / 2;
            float t = _max <= _min ? 0f : (_value - _min) / (float)(_max - _min);
            int tx = (int)Math.Round(x1 + (x2 - x1) * t);
            using (var b = new SolidBrush(Theme.Line2)) g.FillRectangle(b, x1, cy - 2, x2 - x1, 4);
            if (tx > x1)
                using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, x1, cy - 2, tx - x1, 4);
            using (var b = new SolidBrush(Theme.AccentDark))
                g.FillEllipse(b, tx - 6, cy - 6, 12, 12);
            using (var b = new SolidBrush(Color.White))
                g.FillEllipse(b, tx - 4, cy - 4, 8, 8);
            if (Focused)
                using (var p = new Pen(Theme.Accent, 2)) g.DrawEllipse(p, tx - 8, cy - 8, 16, 16);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            Focus();
            Capture = true;
            SetFromX(e.X);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (Capture && (e.Button & MouseButtons.Left) != 0) SetFromX(e.X);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            Capture = false;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Left || e.KeyCode == Keys.Down) { Value -= _smallChange; e.Handled = true; }
            else if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Up) { Value += _smallChange; e.Handled = true; }
            else if (e.KeyCode == Keys.Home) { Value = _min; e.Handled = true; }
            else if (e.KeyCode == Keys.End) { Value = _max; e.Handled = true; }
            base.OnKeyDown(e);
        }

        private void SetFromX(int x)
        {
            int x1 = 8, x2 = Math.Max(x1 + 2, Width - 8);
            float t = Math.Max(0f, Math.Min(1f, (x - x1) / (float)(x2 - x1)));
            Value = _min + (int)Math.Round((_max - _min) * t);
        }
    }
}

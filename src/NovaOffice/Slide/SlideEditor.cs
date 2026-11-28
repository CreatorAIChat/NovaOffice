using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.Slide
{
    /// <summary>幻灯片编辑器：缩略图栏 + 16:9 画布 + 对象拖拽缩放 + 文本覆盖编辑。</summary>
    public class SlideEditor : Control, IEditor
    {
        private Deck _deck = Deck.CreateEmpty();
        private int _sel = -1;
        private int _thumbScroll;
        private float _userZoom = 1f;
        private float _scale = 1f;
        private PointF _origin;

        private const int ThumbW = 172;
        private const int ThumbMargin = 22;
        private const int ThumbGap = 30;
        private const int HeadH = 46;

        private bool _dirty;
        private readonly List<byte[]> _undo = new List<byte[]>();
        private readonly List<byte[]> _redo = new List<byte[]>();

        private readonly TextBox _txt;
        private int _editing = -1;
        private byte[] _editSnapshot;
        private bool _committing;

        private int _dragMode; // 1 移动 2 缩放
        private int _dragHandle;
        private PointF _dragStart;
        private RectangleF _dragOrig;
        private byte[] _dragSnapshot;

        public SlideEditor()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = Theme.Stage;
            TabStop = true;
            Font = Theme.F(10f);

            _txt = new TextBox
            {
                Multiline = true,
                BorderStyle = BorderStyle.None,
                Visible = false,
                AcceptsReturn = true,
                WordWrap = true,
                ScrollBars = ScrollBars.None,
                BackColor = Color.White,
                ForeColor = Theme.Ink,
                Font = Theme.F(26f)
            };
            _txt.KeyDown += TxtKeyDown;
            _txt.LostFocus += (s, e) => { if (_editing >= 0) CommitEdit(); };
            Controls.Add(_txt);
        }

        public EditorKind Kind { get { return EditorKind.Slide; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty; } }
        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }
        public string SuggestedExt { get { return ".pptx"; } }
        public string DefaultFileName { get { return Lang.S("未命名演示"); } }
        public Deck Deck { get { return _deck; } }
        public int SelectedIndex { get { return _sel; } }

        public event EventHandler StateChanged;

        public string StatusInfo
        {
            get
            {
                var page = _deck.Current;
                string sel = _sel >= 0 && _sel < page.Elements.Count ? Lang.S("已选中对象") : Lang.S("未选中");
                return Lang.F("第 {0} / {1} 页   ·   16:9   ·   {2} 个对象   ·   {3}",
                    _deck.Active + 1, _deck.Pages.Count, page.Elements.Count, sel);
            }
        }

        // ---------------- 文件 ----------------

        public void NewBlank()
        {
            _deck = Deck.CreateEmpty();
            _sel = -1;
            _thumbScroll = 0;
            _dirty = false;
            _undo.Clear();
            _redo.Clear();
            CloseEditor(false);
            RaiseState();
            Invalidate();
        }

        public void LoadFile(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            _deck = ext == ".nvppt" || ext == ".nvslide" ? DeckIO.Load(path) : PptxIO.Load(path);
            _sel = -1;
            _thumbScroll = 0;
            _dirty = false;
            _undo.Clear();
            _redo.Clear();
            CloseEditor(false);
            RaiseState();
            Invalidate();
        }

        public void SaveTo(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".nvppt" || ext == ".nvslide") DeckIO.Save(_deck, path);
            else PptxIO.Save(_deck, path);
            _dirty = false;
            RaiseState();
        }

        public void Undo()
        {
            if (_undo.Count == 0) return;
            CloseEditor(false);
            var current = DeckIO.ToBytes(_deck);
            var prev = _undo[_undo.Count - 1];
            _undo.RemoveAt(_undo.Count - 1);
            _redo.Add(current);
            _deck = DeckIO.FromBytes(prev);
            _sel = -1;
            _dirty = true;
            RaiseState();
            Invalidate();
        }

        public void Redo()
        {
            if (_redo.Count == 0) return;
            CloseEditor(false);
            var current = DeckIO.ToBytes(_deck);
            var next = _redo[_redo.Count - 1];
            _redo.RemoveAt(_redo.Count - 1);
            _undo.Add(current);
            _deck = DeckIO.FromBytes(next);
            _sel = -1;
            _dirty = true;
            RaiseState();
            Invalidate();
        }

        private void Snapshot(byte[] state = null)
        {
            _undo.Add(state ?? DeckIO.ToBytes(_deck));
            if (_undo.Count > 32) _undo.RemoveAt(0);
            _redo.Clear();
        }

        public void ZoomIn() { SetZoom(_userZoom + 0.1f); }
        public void ZoomOut() { SetZoom(_userZoom - 0.1f); }
        public void ResetZoom() { SetZoom(1f); }
        public void MarkDirty() { _dirty = true; RaiseState(); Invalidate(); }

        private void SetZoom(float z)
        {
            _userZoom = Math.Max(0.4f, Math.Min(2.5f, z));
            Invalidate();
        }

        // ---------------- 几何 ----------------

        private void UpdateGeometry()
        {
            float availW = Math.Max(240, Width - ThumbW - 56);
            float availH = Math.Max(140, Height - 64);
            float fit = Math.Min(availW / Deck.SlideW, availH / Deck.SlideH);
            _scale = Math.Max(0.05f, fit * _userZoom);
            float w = Deck.SlideW * _scale;
            float h = Deck.SlideH * _scale;
            _origin = new PointF(ThumbW + (Width - ThumbW - w) / 2f, (Height - h) / 2f);
        }

        private RectangleF SlideRect
        {
            get { return new RectangleF(_origin.X, _origin.Y, Deck.SlideW * _scale, Deck.SlideH * _scale); }
        }

        private PointF ToSlide(Point p)
        {
            return new PointF((p.X - _origin.X) / _scale, (p.Y - _origin.Y) / _scale);
        }

        private RectangleF ScreenRect(ShEle e)
        {
            return new RectangleF(_origin.X + e.X * _scale, _origin.Y + e.Y * _scale, Math.Max(1, e.W * _scale), Math.Max(1, e.H * _scale));
        }

        private static RectangleF Normalized(RectangleF r)
        {
            float x = Math.Min(r.Left, r.Right), y = Math.Min(r.Top, r.Bottom);
            float w = Math.Abs(r.Width), h = Math.Abs(r.Height);
            if (w < 1) w = 1;
            if (h < 1) h = 1;
            return new RectangleF(x, y, w, h);
        }

        // ---------------- 绘制 ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            UpdateGeometry();
            var g = e.Graphics;
            g.Clear(Theme.Stage);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            PaintThumbs(g);

            var sr = SlideRect;
            Theme.Shadow(g, sr, 3, 12, 46);
            using (var b = new SolidBrush(Color.White)) g.FillRectangle(b, sr);
            var clip = g.Clip;
            g.SetClip(sr);
            SlideRender.PaintSlide(g, _deck.Current, sr);
            g.Clip = clip;
            using (var p = new Pen(Theme.Line2, 1)) g.DrawRectangle(p, sr.X, sr.Y, sr.Width, sr.Height);

            if (_editing < 0 && _sel >= 0 && _sel < _deck.Current.Elements.Count)
                PaintSelection(g, _deck.Current.Elements[_sel]);

            if (_sel >= 0 && _editing < 0)
            {
                var el = _deck.Current.Elements[_sel];
                if (el.Kind == ShKind.Text && string.IsNullOrEmpty(el.Text))
                {
                    var r = ScreenRect(el);
                    Theme.UiText(g, "双击输入文字", Theme.F(Math.Max(8f, 16f * _scale)), Theme.Muted,
                        Rectangle.Round(r), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                }
            }

            if (_editing >= 0)
            {
                var r = ScreenRect(_deck.Current.Elements[_editing]);
                using (var p = new Pen(Theme.Accent, 1.5f)) g.DrawRectangle(p, r.X - 2, r.Y - 2, r.Width + 4, r.Height + 4);
            }
        }

        private void PaintThumbs(Graphics g)
        {
            using (var b = new SolidBrush(Theme.Panel)) g.FillRectangle(b, 0, 0, ThumbW, Height);
            using (var p = new Pen(Theme.Line, 1)) g.DrawLine(p, ThumbW, 0, ThumbW, Height);

            Theme.UiText(g, "页面", Theme.F(11f, FontStyle.Bold), Theme.Ink, 20, 14, 100, 20);
            Theme.UiText(g, _deck.Pages.Count + " 页", Theme.N(9f), Theme.Muted, ThumbW - 60, 14, 42, 20,
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            int tw = ThumbW - ThumbMargin * 2 - 14;
            int th = (int)Math.Round(tw * 9.0 / 16.0);
            int step = th + ThumbGap;

            int maxScroll = Math.Max(0, HeadH + _deck.Pages.Count * step + 16 - Height);
            _thumbScroll = Math.Max(0, Math.Min(maxScroll, _thumbScroll));

            var old = g.Clip;
            g.SetClip(new Rectangle(0, HeadH, ThumbW, Math.Max(0, Height - HeadH)));
            for (int i = 0; i < _deck.Pages.Count; i++)
            {
                int y = HeadH + i * step - _thumbScroll;
                if (y > Height || y + th < 0) continue;

                var tr = new Rectangle(ThumbMargin + 14, y, tw, th);
                using (var b = new SolidBrush(Color.White)) g.FillRectangle(b, tr);
                var inner = g.Clip;
                g.SetClip(tr, CombineMode.Intersect);
                try { SlideRender.PaintSlide(g, _deck.Pages[i], tr); } catch { }
                g.Clip = inner;

                bool active = i == _deck.Active;
                using (var p = new Pen(active ? Theme.Accent : Theme.Line2, active ? 2f : 1f))
                    g.DrawRectangle(p, tr.X, tr.Y, tr.Width, tr.Height);

                string num = (i + 1).ToString("00");
                Theme.UiText(g, num, Theme.N(9f, active ? FontStyle.Bold : FontStyle.Regular), active ? Theme.AccentDark : Theme.Muted,
                    8, y, 22, th, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

                if (active)
                {
                    using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, 4, y, 3, th);
                }
            }
            g.Clip = old;
        }

        private void PaintSelection(Graphics g, ShEle el)
        {
            var r = ScreenRect(el);
            using (var p = new Pen(Theme.Accent, 1.4f) { DashStyle = DashStyle.Dash })
                g.DrawRectangle(p, r.X, r.Y, r.Width, r.Height);

            foreach (var h in HandleRects(r))
            {
                using (var b = new SolidBrush(Color.White)) g.FillRectangle(b, h);
                using (var p = new Pen(Theme.AccentDark, 1f)) g.DrawRectangle(p, h.X, h.Y, h.Width, h.Height);
            }
        }

        private static RectangleF[] HandleRects(RectangleF r)
        {
            const float s = 7f;
            float cx = r.X + r.Width / 2f, cy = r.Y + r.Height / 2f;
            var pts = new PointF[]
            {
                new PointF(r.Left, r.Top), new PointF(cx, r.Top), new PointF(r.Right, r.Top),
                new PointF(r.Left, cy), new PointF(r.Right, cy),
                new PointF(r.Left, r.Bottom), new PointF(cx, r.Bottom), new PointF(r.Right, r.Bottom)
            };
            var list = new RectangleF[8];
            for (int i = 0; i < 8; i++)
                list[i] = new RectangleF(pts[i].X - s / 2, pts[i].Y - s / 2, s, s);
            return list;
        }

        // ---------------- 命中 ----------------

        private int HitShape(PointF p)
        {
            var els = _deck.Current.Elements;
            for (int i = els.Count - 1; i >= 0; i--)
            {
                var e = els[i];
                if (e.Kind == ShKind.Line)
                {
                    var a = new PointF(e.X, e.Y);
                    var b = new PointF(e.X + e.W, e.Y + e.H);
                    if (DistanceToSegment(p, a, b) <= 8f / Math.Max(0.2f, _scale)) return i;
                }
                else
                {
                    var r = new RectangleF(e.X, e.Y, Math.Max(4, e.W), Math.Max(4, e.H));
                    if (r.Contains(p)) return i;
                }
            }
            return -1;
        }

        private static float DistanceToSegment(PointF p, PointF a, PointF b)
        {
            float dx = b.X - a.X, dy = b.Y - a.Y;
            float len = dx * dx + dy * dy;
            if (len < 0.0001f) return (float)Math.Sqrt((p.X - a.X) * (p.X - a.X) + (p.Y - a.Y) * (p.Y - a.Y));
            float t = ((p.X - a.X) * dx + (p.Y - a.Y) * dy) / len;
            t = Math.Max(0, Math.Min(1, t));
            float x = a.X + t * dx, y = a.Y + t * dy;
            return (float)Math.Sqrt((p.X - x) * (p.X - x) + (p.Y - y) * (p.Y - y));
        }

        private int HandleHit(Point p)
        {
            if (_sel < 0 || _sel >= _deck.Current.Elements.Count) return -1;
            var r = ScreenRect(_deck.Current.Elements[_sel]);
            var hs = HandleRects(r);
            for (int i = 0; i < 8; i++)
                if (RectangleF.Inflate(hs[i], 3, 3).Contains(p)) return i;
            return -1;
        }

        // ---------------- 鼠标 ----------------

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            UpdateGeometry();

            if (e.Button != MouseButtons.Left) return;

            if (e.X < ThumbW)
            {
                int idx = ThumbHit(e.Y);
                if (idx >= 0 && idx != _deck.Active)
                {
                    CloseEditor(true);
                    _deck.Active = idx;
                    _sel = -1;
                    RaiseState();
                    Invalidate();
                }
                return;
            }

            if (e.Y > SlideRect.Bottom + 2 || e.Y < SlideRect.Top - 2) return;

            PointF p = ToSlide(e.Location);
            int hit = HitShape(p);
            if (hit < 0)
            {
                if (_sel >= 0) { _sel = -1; Invalidate(); RaiseState(); }
                return;
            }

            if (_editing >= 0 && _editing != hit) CloseEditor(true);
            _sel = hit;
            var el = _deck.Current.Elements[hit];
            _dragOrig = new RectangleF(el.X, el.Y, el.W, el.H);
            _dragStart = p;
            _dragSnapshot = DeckIO.ToBytes(_deck);

            int handle = HandleHit(e.Location);
            _dragMode = handle >= 0 ? 2 : 1;
            _dragHandle = handle;

            Invalidate();
            RaiseState();
        }

        private int ThumbHit(int y)
        {
            int tw = ThumbW - ThumbMargin * 2 - 14;
            int th = (int)Math.Round(tw * 9.0 / 16.0);
            int step = th + ThumbGap;
            int local = y - HeadH + _thumbScroll;
            if (local < 0) return -1;
            int idx = local / step;
            int inStep = local % step;
            if (idx >= 0 && idx < _deck.Pages.Count && inStep <= th) return idx;
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragMode == 0) return;
            UpdateGeometry();
            PointF p = ToSlide(e.Location);
            var el = _deck.Current.Elements[_sel];
            float dx = p.X - _dragStart.X, dy = p.Y - _dragStart.Y;

            if (_dragMode == 1)
            {
                float x = _dragOrig.X + dx, y = _dragOrig.Y + dy;
                x = Math.Max(0, Math.Min(Deck.SlideW - el.W, x));
                y = Math.Max(0, Math.Min(Deck.SlideH - el.H, y));
                el.X = x;
                el.Y = y;
            }
            else
            {
                float l = _dragOrig.Left, t = _dragOrig.Top, r = _dragOrig.Right, b = _dragOrig.Bottom;
                if (_dragHandle == 0 || _dragHandle == 3 || _dragHandle == 5) l += dx;
                if (_dragHandle == 2 || _dragHandle == 4 || _dragHandle == 7) r += dx;
                if (_dragHandle == 0 || _dragHandle == 1 || _dragHandle == 2) t += dy;
                if (_dragHandle == 5 || _dragHandle == 6 || _dragHandle == 7) b += dy;

                var nr = Normalized(new RectangleF(l, t, r - l, b - t));
                nr.X = Math.Max(0, Math.Min(Deck.SlideW - 8, nr.X));
                nr.Y = Math.Max(0, Math.Min(Deck.SlideH - 8, nr.Y));
                if (nr.Right > Deck.SlideW) nr.Width = Deck.SlideW - nr.X;
                if (nr.Bottom > Deck.SlideH) nr.Height = Deck.SlideH - nr.Y;
                el.X = nr.X;
                el.Y = nr.Y;
                el.W = Math.Max(8, nr.Width);
                el.H = Math.Max(el.Kind == ShKind.Line ? 0 : 8, nr.Height);
            }

            _dirty = true;
            Invalidate();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_dragMode != 0 && _sel >= 0)
            {
                var el = _deck.Current.Elements[_sel];
                if (Math.Abs(el.X - _dragOrig.X) > 0.5f || Math.Abs(el.Y - _dragOrig.Y) > 0.5f ||
                    Math.Abs(el.W - _dragOrig.Width) > 0.5f || Math.Abs(el.H - _dragOrig.Height) > 0.5f)
                {
                    Snapshot(_dragSnapshot);
                    _dirty = true;
                }
            }
            _dragMode = 0;
            _dragHandle = -1;
            _dragSnapshot = null;
            RaiseState();
            Invalidate();
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (e.X < ThumbW) return;
            UpdateGeometry();
            int hit = HitShape(ToSlide(e.Location));
            if (hit >= 0)
            {
                _sel = hit;
                OpenEditor(hit, false);
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if ((ModifierKeys & Keys.Control) != 0)
            {
                SetZoom(_userZoom + (e.Delta > 0 ? 0.1f : -0.1f));
                return;
            }
            if (e.X < ThumbW)
            {
                _thumbScroll -= e.Delta / 120 * 40;
                Invalidate();
            }
        }

        // ---------------- 键盘 ----------------

        protected override bool IsInputKey(Keys keyData)
        {
            if ((keyData & Keys.KeyCode) == Keys.Delete || (keyData & Keys.KeyCode) == Keys.Left ||
                (keyData & Keys.KeyCode) == Keys.Right || (keyData & Keys.KeyCode) == Keys.Up ||
                (keyData & Keys.KeyCode) == Keys.Down) return true;
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.F5) { Present(); e.Handled = true; return; }
            if (e.KeyCode == Keys.Escape) { if (_editing >= 0) { CloseEditor(true); e.Handled = true; } return; }

            if (_editing >= 0) return;

            if (e.Control && e.KeyCode == Keys.B) { ToggleBold(); e.Handled = true; return; }
            if (e.Control && e.KeyCode == Keys.I) { ToggleItalic(); e.Handled = true; return; }
            if (e.Control && e.KeyCode == Keys.D) { DuplicateSelected(); e.Handled = true; return; }

            if (e.KeyCode == Keys.Delete) { DeleteSelected(); e.Handled = true; return; }

            if (_sel >= 0)
            {
                float step = e.Shift ? 10f : 2f;
                var el = _deck.Current.Elements[_sel];
                bool moved = true;
                switch (e.KeyCode)
                {
                    case Keys.Left: el.X = Math.Max(0, el.X - step); break;
                    case Keys.Right: el.X = Math.Min(Deck.SlideW - el.W, el.X + step); break;
                    case Keys.Up: el.Y = Math.Max(0, el.Y - step); break;
                    case Keys.Down: el.Y = Math.Min(Deck.SlideH - el.H, el.Y + step); break;
                    default: moved = false; break;
                }
                if (moved)
                {
                    Snapshot();
                    _dirty = true;
                    e.Handled = true;
                    Invalidate();
                    RaiseState();
                }
            }
        }

        // ---------------- 文本编辑 ----------------

        public void BeginTextEdit()
        {
            if (_sel >= 0) OpenEditor(_sel, true);
        }

        private void OpenEditor(int index, bool selectAll)
        {
            if (index < 0 || index >= _deck.Current.Elements.Count) return;
            CommitEdit();
            var el = _deck.Current.Elements[index];
            _editing = index;
            _editSnapshot = DeckIO.ToBytes(_deck);
            _sel = index;

            UpdateGeometry();
            var r = ScreenRect(el);
            _txt.Bounds = new Rectangle((int)r.X, (int)r.Y, Math.Max(40, (int)r.Width), Math.Max(30, (int)r.Height));
            float pt = Math.Max(9f, Math.Min(72f, el.FontSize * 0.75f * _scale));
            var style = FontStyle.Regular;
            if (el.Bold) style |= FontStyle.Bold;
            if (el.Italic) style |= FontStyle.Italic;
            _txt.Font = Theme.F(pt, style);
            _txt.ForeColor = el.Color;
            _txt.BackColor = Color.White;
            _txt.Text = el.Text ?? "";
            _txt.Visible = true;
            _txt.BringToFront();
            _txt.Focus();
            if (selectAll) _txt.SelectAll();
            else _txt.SelectionStart = _txt.TextLength;
            Invalidate();
        }

        private void TxtKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                CommitEdit();
                Focus();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.SuppressKeyPress = true;
                CloseEditor(true);
                Focus();
            }
        }

        private void CommitEdit()
        {
            if (_committing) return;
            if (_editing < 0) return;
            _committing = true;
            try
            {
                int idx = _editing;
                if (idx >= 0 && idx < _deck.Current.Elements.Count)
                {
                    var el = _deck.Current.Elements[idx];
                    string text = _txt.Text.Replace("\r\n", "\n").Replace('\r', '\n');
                    if (text != el.Text)
                    {
                        Snapshot(_editSnapshot);
                        el.Text = text;
                        _dirty = true;
                    }
                }
                CloseEditor(false);
                RaiseState();
                Invalidate();
            }
            finally
            {
                _committing = false;
            }
        }

        private void CloseEditor(bool cancel)
        {
            if (_editing < 0)
            {
                if (_txt.Visible) _txt.Visible = false;
                return;
            }
            _editing = -1;
            _editSnapshot = null;
            _txt.Visible = false;
            Invalidate();
        }

        // ---------------- 命令 ----------------

        private ShEle Sel
        {
            get
            {
                if (_sel < 0 || _sel >= _deck.Current.Elements.Count) return null;
                return _deck.Current.Elements[_sel];
            }
        }

        public void ToggleBold()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Bold = !el.Bold;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void ToggleItalic()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Italic = !el.Italic;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void GrowFont()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.FontSize = Math.Min(200, el.FontSize + 4);
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void ShrinkFont()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.FontSize = Math.Max(8, el.FontSize - 4);
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void CycleAlign()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Align = el.Align == ShAlign.Left ? ShAlign.Center : (el.Align == ShAlign.Center ? ShAlign.Right : ShAlign.Left);
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public SlideTransition CurrentTransition { get { return _deck.Current.Transition; } }

        public string TransitionName
        {
            get
            {
                switch (_deck.Current.Transition)
                {
                    case SlideTransition.Fade: return "淡入";
                    case SlideTransition.Push: return "推入";
                    case SlideTransition.Wipe: return "擦除";
                    default: return "无";
                }
            }
        }

        public void CycleTransition()
        {
            Snapshot();
            var t = _deck.Current.Transition;
            _deck.Current.Transition = t == SlideTransition.None ? SlideTransition.Fade
                : (t == SlideTransition.Fade ? SlideTransition.Push
                : (t == SlideTransition.Push ? SlideTransition.Wipe : SlideTransition.None));
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void SetTransition(SlideTransition transition)
        {
            if (_deck.Current.Transition == transition) return;
            Snapshot();
            _deck.Current.Transition = transition;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public string CurrentNotes { get { return _deck.Current.Notes ?? ""; } }

        public void SetNotes(string text)
        {
            text = text ?? "";
            if ((_deck.Current.Notes ?? "") == text) return;
            Snapshot();
            _deck.Current.Notes = text;
            _dirty = true;
            RaiseState();
        }

        public void CycleTextColor()
        {
            var el = Sel; if (el == null) return;
            Color[] cs = { Theme.Ink, Color.White, Theme.AccentDark, Theme.Blue, Theme.Warn, Theme.Amber };
            Snapshot();
            int i = IndexOfColor(cs, el.Color);
            el.Color = cs[(i + 1) % cs.Length];
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void CycleFill()
        {
            var el = Sel; if (el == null || el.Kind == ShKind.Text || el.Kind == ShKind.Line) return;
            Color[] cs = { Color.Transparent, Theme.Alpha(Theme.Accent, 90), Theme.Alpha(Theme.Blue, 90), Theme.Ink, Theme.Alpha(Theme.Amber, 120), Theme.Paper };
            Snapshot();
            int i = IndexOfColor(cs, el.Fill);
            el.Fill = cs[(i + 1) % cs.Length];
            _dirty = true;
            Invalidate(); RaiseState();
        }

        private static int IndexOfColor(Color[] cs, Color c)
        {
            for (int i = 0; i < cs.Length; i++)
                if (cs[i].ToArgb() == c.ToArgb()) return i;
            return 0;
        }

        public void DeleteSelected()
        {
            if (_sel < 0) return;
            Snapshot();
            _deck.Current.Elements.RemoveAt(_sel);
            _sel = -1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void DuplicateSelected()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            var copy = el.Clone();
            copy.X = Math.Min(Deck.SlideW - copy.W, copy.X + 24);
            copy.Y = Math.Min(Deck.SlideH - copy.H, copy.Y + 24);
            _deck.Current.Elements.Add(copy);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void BringFront()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            _deck.Current.Elements.RemoveAt(_sel);
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate();
        }

        public void SendBack()
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            _deck.Current.Elements.RemoveAt(_sel);
            _deck.Current.Elements.Insert(0, el);
            _sel = 0;
            _dirty = true;
            Invalidate();
        }

        public void AddTextBox()
        {
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Text,
                X = 340, Y = 300, W = 600, H = 110,
                Text = "在此输入文字",
                FontSize = 28,
                Color = Theme.Ink
            };
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
            OpenEditor(_sel, true);
        }

        public void AddRect()
        {
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Rect,
                X = 390, Y = 250, W = 500, H = 240,
                Fill = Theme.Alpha(Theme.Accent, 80),
                Line = Theme.AccentDark
            };
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void AddEllipse()
        {
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Ellipse,
                X = 470, Y = 210, W = 340, H = 300,
                Fill = Theme.Alpha(Theme.Blue, 80),
                Line = Theme.Blue
            };
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void AddLine()
        {
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Line,
                X = 300, Y = 420, W = 640, H = 0,
                Line = Theme.Ink
            };
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void AddImage(string path)
        {
            byte[] data = File.ReadAllBytes(path);
            string ext = Path.GetExtension(path);
            ext = string.IsNullOrEmpty(ext) ? "png" : ext.TrimStart('.').ToLowerInvariant();
            if (ext == "jpeg") ext = "jpg";

            float iw = 900, ih = 600;
            try
            {
                using (var img = Image.FromFile(path))
                {
                    iw = img.Width;
                    ih = img.Height;
                }
            }
            catch { }

            float maxW = 900f, maxH = 560f;
            float ratio = Math.Min(maxW / Math.Max(1, iw), maxH / Math.Max(1, ih));
            if (ratio > 1) ratio = 1;
            float w = Math.Max(32, iw * ratio);
            float h = Math.Max(32, ih * ratio);

            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Image,
                X = (Deck.SlideW - w) / 2f,
                Y = (Deck.SlideH - h) / 2f,
                W = w,
                H = h,
                ImageData = data,
                ImageExt = ext,
                ImageName = Path.GetFileName(path)
            };
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        // ---------------- 页面 ----------------

        public void AddChart(PptChartKind kind, string title, bool legend, List<string> cats, List<double> vals)
        {
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Chart,
                X = 240, Y = 190, W = 800, H = 430,
                ChartKind = kind,
                ChartTitle = string.IsNullOrWhiteSpace(title) ? "NOVA 图表" : title.Trim(),
                ChartLegend = legend
            };
            foreach (string c in cats) el.ChartCats.Add(c);
            foreach (double v in vals) el.ChartVals.Add(v);
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public bool UpdateSelectedChart(PptChartKind kind, string title, bool legend, List<string> cats, List<double> vals)
        {
            var el = Sel;
            if (el == null || el.Kind != ShKind.Chart) return false;
            Snapshot();
            el.ChartKind = kind;
            el.ChartTitle = string.IsNullOrWhiteSpace(title) ? "NOVA 图表" : title.Trim();
            el.ChartLegend = legend;
            el.ChartCats.Clear();
            el.ChartVals.Clear();
            foreach (string c in cats) el.ChartCats.Add(c);
            foreach (double v in vals) el.ChartVals.Add(v);
            _dirty = true;
            Invalidate(); RaiseState();
            return true;
        }

        public ShEle SelectedElement { get { return Sel; } }

        public void AddTable(int rows, int cols, string[] cells)
        {
            if (rows < 1 || cols < 1) return;
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.Table,
                X = 180, Y = 470, W = 920, H = Math.Max(80, 40 * rows),
                TableRows = rows, TableCols = cols,
                TableHeaderFill = Color.FromArgb(238, 243, 248),
                FontSize = 20
            };
            el.EnsureTable();
            for (int i = 0; i < cells.Length && i < el.TableCells.Count; i++)
                el.TableCells[i] = cells[i] ?? "";
            for (int i = _deck.Current.Elements.Count - 1; i >= 0; i--)
                if (_deck.Current.Elements[i].Placeholder == "body") _deck.Current.Elements.RemoveAt(i);
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public bool UpdateSelectedTable(int rows, int cols, string[] cells)
        {
            var el = Sel;
            if (el == null || el.Kind != ShKind.Table) return false;
            if (rows < 1 || cols < 1) return false;
            Snapshot();
            el.TableRows = rows;
            el.TableCols = cols;
            el.EnsureTable();
            for (int i = 0; i < cells.Length && i < el.TableCells.Count; i++)
                el.TableCells[i] = cells[i] ?? "";
            _dirty = true;
            Invalidate(); RaiseState();
            return true;
        }

        public void AddSmartArt(SmartLayoutKind layout, string[] items, Color accent)
        {
            Snapshot();
            var el = new ShEle
            {
                Kind = ShKind.SmartArt,
                X = 180, Y = 350, W = 920, H = 280,
                SmartLayout = layout,
                SmartAccent = accent
            };
            foreach (string s in items ?? new string[0]) el.SmartItems.Add(s);
            for (int i = _deck.Current.Elements.Count - 1; i >= 0; i--)
                if (_deck.Current.Elements[i].Placeholder == "body") _deck.Current.Elements.RemoveAt(i);
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void UpdateSelectedSmartArt(SmartLayoutKind layout, string[] items, Color accent)
        {
            var el = Sel;
            if (el == null || el.Kind != ShKind.SmartArt) return;
            Snapshot();
            el.SmartLayout = layout;
            el.SmartAccent = accent;
            el.SmartItems.Clear();
            foreach (string s in items ?? new string[0]) el.SmartItems.Add(s);
            _dirty = true;
            Invalidate(); RaiseState();
        }

        /// <summary>按母版占位符生成可编辑对象；已存在同类型占位时只同步位置与格式。</summary>
        public int ApplyMasterPlaceholders()
        {
            Snapshot();
            int added = 0;
            bool hasSmart = false;
            foreach (var e in _deck.Current.Elements) if (e.Kind == ShKind.SmartArt) hasSmart = true;
            foreach (var mp in _deck.Master.Placeholders)
            {
                if (mp.Type == "body" && hasSmart) continue;
                ShEle found = null;
                foreach (var e in _deck.Current.Elements)
                    if (string.Equals(e.Placeholder, mp.Type, StringComparison.OrdinalIgnoreCase)) { found = e; break; }
                if (found == null)
                {
                    found = new ShEle
                    {
                        Kind = ShKind.Text,
                        Placeholder = mp.Type,
                        FontSize = mp.FontSize,
                        Bold = mp.Bold,
                        Color = mp.Color,
                        Text = mp.Type == "title" ? "单击编辑标题" : (mp.Type == "body" ? "单击添加正文" : (mp.Type == "footer" ? "NOVA OFFICE" : "1"))
                    };
                    _deck.Current.Elements.Add(found);
                    added++;
                }
                found.X = mp.X; found.Y = mp.Y; found.W = mp.W; found.H = mp.H;
                found.FontSize = mp.FontSize; found.Bold = mp.Bold; found.Color = mp.Color;
                if (mp.Type == "slideNumber") found.Align = ShAlign.Right;
            }
            _dirty = true;
            Invalidate(); RaiseState();
            return added;
        }

        public int PlaceholderCount
        {
            get
            {
                int n = 0;
                foreach (var e in _deck.Current.Elements) if (!string.IsNullOrEmpty(e.Placeholder)) n++;
                return n;
            }
        }

        public SlideMaster Master { get { return _deck.Master; } }

        public void SetMaster(SlideMaster master)
        {
            if (master == null) return;
            Snapshot();
            _deck.Master = master.Clone();
            _dirty = true;
            Invalidate(); RaiseState();
        }


        public SlidePage CurrentPage { get { return _deck.Current; } }

        public void SetAnimations(List<SlideAnim> animations)
        {
            Snapshot();
            _deck.Current.Animations.Clear();
            foreach (var a in animations) _deck.Current.Animations.Add(a);
            _dirty = true;
            RaiseState();
            Invalidate();
        }

        public int AnimationCount { get { return _deck.Current.Animations.Count; } }

        public void AddSlide()
        {
            Snapshot();
            var p = new SlidePage { Bg = Color.White };
            _deck.Pages.Insert(_deck.Active + 1, p);
            _deck.Active++;
            _sel = -1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void DuplicateSlide()
        {
            Snapshot();
            _deck.Pages.Insert(_deck.Active + 1, _deck.Current.Clone());
            _deck.Active++;
            _sel = -1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void DeleteSlide()
        {
            if (_deck.Pages.Count <= 1) return;
            Snapshot();
            _deck.Pages.RemoveAt(_deck.Active);
            if (_deck.Active >= _deck.Pages.Count) _deck.Active = _deck.Pages.Count - 1;
            _sel = -1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void MoveSlide(int dir)
        {
            int target = _deck.Active + dir;
            if (target < 0 || target >= _deck.Pages.Count) return;
            Snapshot();
            var p = _deck.Pages[_deck.Active];
            _deck.Pages.RemoveAt(_deck.Active);
            _deck.Pages.Insert(target, p);
            _deck.Active = target;
            _sel = -1;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void CycleSlideBg()
        {
            Snapshot();
            Color[] cs = { Color.White, Theme.Paper, Theme.Ink, Color.FromArgb(12, 14, 18) };
            var p = _deck.Current;
            int i = IndexOfColor(cs, p.Bg);
            p.Bg = cs[(i + 1) % cs.Length];
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void Present()
        {
            CommitEdit();
            using (var f = new SlideShowForm(_deck, _deck.Active))
                f.ShowDialog(FindForm());
        }

        // ---------------- Office 常用能力 ----------------

        public bool HasSelectedObject { get { return Sel != null; } }
        public bool CurrentBold { get { var el = Sel; return el != null && el.Bold; } }
        public bool CurrentItalic { get { var el = Sel; return el != null && el.Italic; } }
        public float CurrentFontSize { get { var el = Sel; return el == null ? 0f : el.FontSize; } }
        public int SlideCount { get { return _deck.Pages.Count; } }

        public void SetFontSize(float size)
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.FontSize = Math.Max(8f, Math.Min(200f, size));
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void SetTextColor(Color color)
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Color = color;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void SetFillColor(Color color)
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Fill = color;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void SetLineColor(Color color)
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Line = color;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void SetAlign(ShAlign align)
        {
            var el = Sel; if (el == null) return;
            Snapshot();
            el.Align = align;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void SetSlideBackground(Color color)
        {
            Snapshot();
            _deck.Current.Bg = color;
            _dirty = true;
            Invalidate(); RaiseState();
        }

        public void PresentFromStart()
        {
            CommitEdit();
            using (var f = new SlideShowForm(_deck, 0))
                f.ShowDialog(FindForm());
        }

        public void PresentCurrent()
        {
            CommitEdit();
            using (var f = new SlideShowForm(_deck, _deck.Active))
                f.ShowDialog(FindForm());
        }

        public static string[] LayoutNames
        {
            get
            {
                return new string[] {
                    Lang.S("标题页"), Lang.S("标题和内容"), Lang.S("两栏内容"), Lang.S("空白页")
                };
            }
        }

        public int CurrentLayoutHint
        {
            get
            {
                var p = _deck.Current;
                if (p.Elements.Count == 0) return 3;
                if (p.Elements.Count == 1 && p.Elements[0].Kind == ShKind.Text) return 0;
                if (p.Elements.Count >= 3) return 1;
                return 3;
            }
        }

        public void ApplyLayout(int kind)
        {
            CommitEdit();
            Snapshot();
            var p = _deck.Current;
            p.Elements.Clear();
            p.Bg = Color.White;
            _sel = -1;
            kind = Math.Max(0, Math.Min(3, kind));
            if (kind == 3)
            {
                _dirty = true;
                Invalidate(); RaiseState();
                return;
            }

            var title = new ShEle
            {
                Kind = ShKind.Text, X = 96, Y = kind == 0 ? 210 : 92,
                W = 1088, H = kind == 0 ? 130 : 110,
                Text = Lang.S(kind == 0 ? "在这里输入标题" : "标题"),
                FontSize = kind == 0 ? 54 : 40,
                Bold = true, Color = Color.FromArgb(18, 20, 24), Align = ShAlign.Left
            };
            var bar = new ShEle
            {
                Kind = ShKind.Rect, X = 98, Y = title.Y + title.H + 10,
                W = 120, H = 5, Fill = Theme.Accent, Line = Color.Transparent
            };
            p.Elements.Add(title);
            p.Elements.Add(bar);

            if (kind == 0)
            {
                p.Elements.Add(new ShEle
                {
                    Kind = ShKind.Text, X = 100, Y = 380, W = 900, H = 60,
                    Text = Lang.S("副标题 · 日期 / 作者"),
                    FontSize = 22, Color = Color.FromArgb(120, 126, 136)
                });
            }
            else if (kind == 1)
            {
                p.Elements.Add(new ShEle
                {
                    Kind = ShKind.Text, X = 96, Y = 240, W = 1088, H = 380,
                    Text = Lang.S("点击此处添加正文"),
                    FontSize = 24, Color = Color.FromArgb(38, 43, 52)
                });
            }
            else
            {
                p.Elements.Add(new ShEle
                {
                    Kind = ShKind.Text, X = 96, Y = 250, W = 520, H = 340,
                    Text = Lang.S("左侧内容"),
                    FontSize = 22, Color = Color.FromArgb(38, 43, 52)
                });
                p.Elements.Add(new ShEle
                {
                    Kind = ShKind.Text, X = 664, Y = 250, W = 520, H = 340,
                    Text = Lang.S("右侧内容"),
                    FontSize = 22, Color = Color.FromArgb(38, 43, 52)
                });
            }
            _dirty = true;
            Invalidate(); RaiseState();
        }

        private static ShEle _objectClipboard;
        private static string _objectClipboardText;

        public void CopySelectedObject()
        {
            var el = Sel;
            if (el == null) return;
            _objectClipboard = el.Clone();
            if (el.Kind == ShKind.Table)
            {
                try { Clipboard.SetText(TableToTsv(el)); } catch { }
            }
            _objectClipboardText = ClipboardText();
            RaiseState();
        }

        private static string ClipboardText()
        {
            try { return Clipboard.ContainsText() ? Clipboard.GetText() : ""; } catch { return ""; }
        }

        private static string TableToTsv(ShEle el)
        {
            var sb = new System.Text.StringBuilder();
            for (int r = 0; r < el.TableRows; r++)
            {
                if (r > 0) sb.Append("\r\n");
                for (int c = 0; c < el.TableCols; c++)
                {
                    if (c > 0) sb.Append('\t');
                    sb.Append(el.TableCell(r, c).Replace("\t", " ").Replace("\r", " ").Replace("\n", " "));
                }
            }
            return sb.ToString();
        }

        public bool PasteObject()
        {
            string external = ClipboardText();
            if (external.IndexOf('\t') >= 0 && external != _objectClipboardText)
                return PasteTableFromClipboard(external);
            if (_objectClipboard == null) return PasteTableFromClipboard(external);
            Snapshot();
            var el = _objectClipboard.Clone();
            el.X = Math.Min(Deck.SlideW - 80, el.X + 24);
            el.Y = Math.Min(Deck.SlideH - 60, el.Y + 24);
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
            return true;
        }

        /// <summary>从 Word/Excel 等应用复制来的 Tab 分隔文本，粘贴为 PPT 表格。</summary>
        private bool PasteTableFromClipboard(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf('\t') < 0) return false;
            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            int rows = lines.Length;
            while (rows > 0 && lines[rows - 1].Length == 0) rows--;
            if (rows < 1) return false;
            var cells = new List<string[]>();
            int cols = 0;
            for (int i = 0; i < rows; i++)
            {
                var parts = lines[i].Split('\t');
                if (parts.Length < 2) return false;
                cols = Math.Max(cols, parts.Length);
                cells.Add(parts);
            }
            if (cols < 2) return false;

            Snapshot();
            float h = Math.Max(80f, 40f * rows);
            var el = new ShEle { Kind = ShKind.Table, X = 180f, Y = Math.Min(Deck.SlideH - h - 10f, 470f), W = 920f, H = h };
            el.TableRows = rows;
            el.TableCols = cols;
            el.EnsureTable();
            for (int r = 0; r < rows; r++)
                for (int c = 0; c < cols; c++)
                    if (c < cells[r].Length) el.SetTableCell(r, c, cells[r][c]);
            _deck.Current.Elements.Add(el);
            _sel = _deck.Current.Elements.Count - 1;
            _dirty = true;
            Invalidate(); RaiseState();
            return true;
        }

        public bool SetSelectedImageCrop(float left, float top, float right, float bottom)
        {
            var el = Sel;
            if (el == null || el.Kind != ShKind.Image) return false;
            Snapshot();
            el.CropLeft = ClampCrop(left);
            el.CropTop = ClampCrop(top);
            el.CropRight = ClampCrop(right);
            el.CropBottom = ClampCrop(bottom);
            if (el.CropLeft + el.CropRight > 0.96f)
            {
                float k = 0.96f / (el.CropLeft + el.CropRight);
                el.CropLeft *= k; el.CropRight *= k;
            }
            if (el.CropTop + el.CropBottom > 0.96f)
            {
                float k = 0.96f / (el.CropTop + el.CropBottom);
                el.CropTop *= k; el.CropBottom *= k;
            }
            _dirty = true;
            Invalidate(); RaiseState();
            return true;
        }

        private static float ClampCrop(float v)
        {
            if (float.IsNaN(v) || v < 0f) return 0f;
            return v > 0.48f ? 0.48f : v;
        }

        public bool FindNext(string text, bool matchCase)
        {
            if (string.IsNullOrEmpty(text)) return false;
            int pages = _deck.Pages.Count;
            int startPage = _deck.Active;
            int startEl = _sel + 1;
            for (int k = 0; k < pages; k++)
            {
                int pi = (startPage + k) % pages;
                var page = _deck.Pages[pi];
                int first = (k == 0 ? startEl : 0);
                for (int i = first; i < page.Elements.Count; i++)
                {
                    var el = page.Elements[i];
                    if (!string.IsNullOrEmpty(el.Text) && Contains(el.Text, text, matchCase))
                    {
                        if (_deck.Active != pi) { CommitEdit(); _deck.Active = pi; }
                        _sel = i;
                        Invalidate(); RaiseState();
                        return true;
                    }
                }
            }
            return false;
        }

        private static bool Contains(string source, string text, bool matchCase)
        {
            return !string.IsNullOrEmpty(source) &&
                source.IndexOf(text, matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public bool ReplaceCurrent(string find, string replacement, bool matchCase)
        {
            var el = Sel;
            if (el == null || !Contains(el.Text, find, matchCase))
            {
                if (!FindNext(find, matchCase)) return false;
                el = Sel;
                if (el == null || !Contains(el.Text, find, matchCase)) return false;
            }
            Snapshot();
            el.Text = ReplaceText(el.Text, find, replacement, matchCase);
            _dirty = true;
            Invalidate(); RaiseState();
            return true;
        }

        public int ReplaceAll(string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(find)) return 0;
            int count = 0;
            Snapshot();
            foreach (var page in _deck.Pages)
                foreach (var el in page.Elements)
                    if (Contains(el.Text, find, matchCase))
                    {
                        el.Text = ReplaceText(el.Text, find, replacement, matchCase);
                        count++;
                    }
            if (count > 0) { _dirty = true; Invalidate(); RaiseState(); }
            return count;
        }

        private static string ReplaceText(string source, string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(source)) return source;
            var sb = new System.Text.StringBuilder();
            var cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            int from = 0;
            while (from < source.Length)
            {
                int idx = source.IndexOf(find, from, cmp);
                if (idx < 0) { sb.Append(source, from, source.Length - from); break; }
                sb.Append(source, from, idx - from);
                sb.Append(replacement ?? "");
                from = idx + find.Length;
            }
            return sb.ToString();
        }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }
    }
}

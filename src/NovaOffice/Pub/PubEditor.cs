using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;
using NovaOffice.UI;

namespace NovaOffice.Publishing
{
    /// <summary>出版物编辑器：页面、文字框、形状、图片，拖动/缩放、背景、打印与 PDF。</summary>
    public class PubEditor : UserControl, IEditor
    {
        private PubDocument _doc = PubDocument.CreateBlank();
        private int _current;
        private float _zoom = 0.5f;
        private bool _dirty;
        private string _title = "未命名出版物";
        private readonly ListBox _pages;
        private readonly Panel _scroll;
        private readonly PubCanvas _canvas;
        private readonly Stack<string> _undo = new Stack<string>();
        private readonly Stack<string> _redo = new Stack<string>();
        private string _lastState = "";

        public PubEditor()
        {
            BackColor = Color.FromArgb(238, 241, 245);
            Font = UiScale.UiFont(9.5f);

            var side = new Panel { Dock = DockStyle.Left, Width = 168, BackColor = Color.FromArgb(247, 248, 250) };
            Controls.Add(side);
            side.Controls.Add(new Label { Text = "页面", Location = new Point(12, 10), Size = new Size(120, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) });
            _pages = new ListBox
            {
                Location = new Point(10, 32),
                Size = new Size(148, 410),
                Anchor = AnchorStyles.Top | AnchorStyles.Left,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(9f),
                IntegralHeight = false
            };
            _pages.SelectedIndexChanged += PageChanged;
            side.Controls.Add(_pages);
            var add = new Button { Text = "新建页", Location = new Point(10, 448), Size = new Size(70, 28), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            var del = new Button { Text = "删除页", Location = new Point(84, 448), Size = new Size(70, 28), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            add.Click += (s, e) => AddPage();
            del.Click += (s, e) => DeletePage();
            side.Controls.Add(add); side.Controls.Add(del);
            var tip = new Label { Text = "双击文字编辑\n拖动移动；右下角\n手柄缩放", Location = new Point(10, 484), Size = new Size(148, 58), ForeColor = Theme.Muted, Font = UiScale.UiFont(8f), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            side.Controls.Add(tip);
            side.Resize += (s, e) =>
            {
                _pages.Height = Math.Max(80, side.Height - 158);
                add.Top = side.Height - 100;
                del.Top = side.Height - 100;
                tip.Top = side.Height - 66;
            };

            _scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.FromArgb(232, 236, 241) };
            Controls.Add(_scroll);
            _scroll.BringToFront();
            _canvas = new PubCanvas(this);
            _scroll.Controls.Add(_canvas);
            _scroll.Resize += (s, e) => _canvas.FitToPage();

            _lastState = _doc.ToXml();
        }

        public EditorKind Kind { get { return EditorKind.Publisher; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty; } }
        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }
        public string SuggestedExt { get { return ".nvpub"; } }
        public string DefaultFileName { get { return string.IsNullOrEmpty(_doc.Title) ? "未命名出版物" : _doc.Title; } }
        public string StatusInfo { get { return "出版物  ·  " + _doc.Pages.Count + " 页  ·  第 " + (_current + 1) + " 页  ·  " + (Current == null ? 0 : Current.Elements.Count) + " 个对象"; } }
        public event EventHandler StateChanged;

        public PubDocument Document { get { return _doc; } }
        public PubPage Current { get { return _current >= 0 && _current < _doc.Pages.Count ? _doc.Pages[_current] : null; } }
        public float Zoom { get { return _zoom; } }
        public PubElement Selected { get { return _canvas.Selected; } }

        public void NewBlank()
        {
            _doc = PubDocument.CreateBlank();
            _title = "未命名出版物";
            Apply(_doc);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = _doc.ToXml();
            RaiseState();
        }

        public void LoadFile(string path)
        {
            _doc = PubDocument.Load(path);
            _title = _doc.Title;
            Apply(_doc);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = _doc.ToXml();
            RaiseState();
        }

        public void SaveTo(string path)
        {
            _doc.Title = _title;
            PubDocument.Save(_doc, path);
            _dirty = false;
            RaiseState();
        }

        public void Undo()
        {
            if (_undo.Count == 0) return;
            _redo.Push(_doc.ToXml());
            Apply(PubDocument.FromXml(_undo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void Redo()
        {
            if (_redo.Count == 0) return;
            _undo.Push(_doc.ToXml());
            Apply(PubDocument.FromXml(_redo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void ZoomIn() { SetZoom(Math.Min(1.5f, _zoom + 0.08f)); }
        public void ZoomOut() { SetZoom(Math.Max(0.3f, _zoom - 0.08f)); }
        public void ResetZoom() { SetZoom(0.5f); }
        public void MarkDirty() { _dirty = true; RaiseState(); }

        public void BeginChange()
        {
            _undo.Push(_doc.ToXml());
            _redo.Clear();
            while (_undo.Count > 40)
            {
                var tmp = new Stack<string>();
                while (_undo.Count > 1) tmp.Push(_undo.Pop());
                _undo.Pop();
                while (tmp.Count > 0) _undo.Push(tmp.Pop());
            }
        }

        public void Changed()
        {
            _dirty = true;
            RaiseState();
        }

        public void AddText()
        {
            string text = TextPromptForm.Ask(this, "添加文字", "文字内容", "新建文字", true);
            if (text == null) return;
            BeginChange();
            var e = new PubElement
            {
                Kind = 0, X = 90, Y = 300, W = 600, H = 90,
                Text = text, FontSize = 20f, ColorArgb = unchecked((int)0xFF1F2430)
            };
            Current.Elements.Add(e);
            Select(e);
            Changed();
        }

        public void AddRect()
        {
            BeginChange();
            var e = new PubElement
            {
                Kind = 1, X = 120, Y = 320, W = 300, H = 140,
                FillArgb = unchecked((int)0xFFE8F0FE), LineArgb = unchecked((int)0xFF2F6FED), HasFill = true
            };
            Current.Elements.Add(e);
            Select(e);
            Changed();
        }

        public void AddImage()
        {
            using (var dlg = new OpenFileDialog { Filter = "图片 (*.png;*.jpg;*.jpeg;*.bmp;*.gif)|*.png;*.jpg;*.jpeg;*.bmp;*.gif", Title = "插入图片" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    byte[] bytes = File.ReadAllBytes(dlg.FileName);
                    var img = Image.FromStream(new MemoryStream(bytes));
                    BeginChange();
                    float w = 420f;
                    float h = Math.Max(80f, w * img.Height / Math.Max(1, img.Width));
                    if (h > 420f) { h = 420f; w = h * img.Width / Math.Max(1, img.Height); }
                    var e = new PubElement
                    {
                        Kind = 2, X = 90, Y = 330, W = w, H = h,
                        ImageBase64 = Convert.ToBase64String(bytes),
                        Image = img
                    };
                    Current.Elements.Add(e);
                    Select(e);
                    Changed();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "无法插入图片：" + ex.Message, "出版物", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        public void DeleteSelected()
        {
            var e = Selected; if (e == null || Current == null) return;
            BeginChange();
            Current.Elements.Remove(e);
            _canvas.Selected = null;
            _canvas.Invalidate();
            Changed();
        }

        public void BringFront()
        {
            var e = Selected; if (e == null || Current == null) return;
            int i = Current.Elements.IndexOf(e);
            if (i < 0 || i == Current.Elements.Count - 1) return;
            BeginChange();
            Current.Elements.RemoveAt(i);
            Current.Elements.Add(e);
            Changed();
        }

        public void SendBack()
        {
            var e = Selected; if (e == null || Current == null) return;
            int i = Current.Elements.IndexOf(e);
            if (i <= 0) return;
            BeginChange();
            Current.Elements.RemoveAt(i);
            Current.Elements.Insert(0, e);
            Changed();
        }

        public void ToggleBold()
        {
            var e = Selected; if (e == null || e.Kind != 0) return;
            BeginChange(); e.Bold = !e.Bold; Changed();
        }

        public void ToggleItalic()
        {
            var e = Selected; if (e == null || e.Kind != 0) return;
            BeginChange(); e.Italic = !e.Italic; Changed();
        }

        public void FontUp()
        {
            var e = Selected; if (e == null || e.Kind != 0) return;
            BeginChange(); e.FontSize = Math.Min(120f, e.FontSize + 2f); Changed();
        }

        public void FontDown()
        {
            var e = Selected; if (e == null || e.Kind != 0) return;
            BeginChange(); e.FontSize = Math.Max(6f, e.FontSize - 2f); Changed();
        }

        public void ChooseColor()
        {
            var e = Selected; if (e == null) return;
            using (var d = new ColorDialog())
            {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                BeginChange();
                if (e.Kind == 0) e.ColorArgb = d.Color.ToArgb();
                else if (e.Kind == 1) e.FillArgb = d.Color.ToArgb();
                Changed();
            }
        }

        public void ChooseBackground()
        {
            if (Current == null) return;
            using (var d = new ColorDialog())
            {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                BeginChange();
                Current.BackgroundArgb = d.Color.ToArgb();
                Changed();
            }
        }

        public void EditSelected()
        {
            var e = Selected; if (e == null) return;
            if (e.Kind == 0)
            {
                string text = TextPromptForm.Ask(this, "编辑文字", "文字内容", e.Text, true);
                if (text == null) return;
                BeginChange();
                e.Text = text;
                Changed();
            }
            else if (e.Kind == 2)
            {
                using (var dlg = new OpenFileDialog { Filter = "图片 (*.png;*.jpg;*.jpeg;*.bmp;*.gif)|*.png;*.jpg;*.jpeg;*.bmp;*.gif", Title = "替换图片" })
                {
                    if (dlg.ShowDialog(this) != DialogResult.OK) return;
                    try
                    {
                        byte[] bytes = File.ReadAllBytes(dlg.FileName);
                        var img = Image.FromStream(new MemoryStream(bytes));
                        BeginChange();
                        e.ImageBase64 = Convert.ToBase64String(bytes);
                        e.Image = img;
                        Changed();
                    }
                    catch { }
                }
            }
        }

        public void SelectElement(PubElement e)
        {
            _canvas.Selected = e;
            _canvas.Invalidate();
        }

        private void Select(PubElement e)
        {
            _canvas.Selected = e;
            _canvas.Invalidate();
        }

        public void AddPage()
        {
            BeginChange();
            var p = new PubPage();
            _doc.Pages.Add(p);
            _current = _doc.Pages.Count - 1;
            RefreshPages();
            _pages.SelectedIndex = _current;
            ShowCurrent();
            Changed();
        }

        public void DeletePage()
        {
            if (_doc.Pages.Count <= 1) return;
            if (MessageBox.Show(this, "删除当前页？", "出版物", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            BeginChange();
            _doc.Pages.RemoveAt(_current);
            if (_current >= _doc.Pages.Count) _current = _doc.Pages.Count - 1;
            RefreshPages();
            _pages.SelectedIndex = _current;
            ShowCurrent();
            Changed();
        }

        public List<Bitmap> RenderPages(float scale)
        {
            var list = new List<Bitmap>();
            foreach (var p in _doc.Pages) list.Add(PubRenderer.RenderPage(p, scale));
            return list;
        }

        public void BeginDragChange() { BeginChange(); }

        private void PageChanged(object sender, EventArgs e)
        {
            if (_pages.SelectedIndex < 0 || _pages.SelectedIndex == _current) return;
            _current = _pages.SelectedIndex;
            ShowCurrent();
        }

        private void SetZoom(float z)
        {
            _zoom = z;
            _canvas.FitToPage();
            RaiseState();
        }

        private void Apply(PubDocument d)
        {
            _doc = d;
            if (_doc.Pages.Count == 0) _doc.Pages.Add(new PubPage());
            _current = 0;
            RefreshPages();
            _pages.SelectedIndex = 0;
            ShowCurrent();
        }

        private void RefreshPages()
        {
            _pages.Items.Clear();
            for (int i = 0; i < _doc.Pages.Count; i++) _pages.Items.Add("第 " + (i + 1) + " 页");
        }

        private void ShowCurrent()
        {
            _canvas.Selected = null;
            _canvas.FitToPage();
            _canvas.Invalidate();
            RaiseState();
        }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }
    }

    /// <summary>GDI+ 页面画布：绘制、命中、拖动、缩放。</summary>
    public class PubCanvas : Control
    {
        private readonly PubEditor _owner;
        private bool _drag;
        private bool _resize;
        private float _dx, _dy;
        private float _startW, _startH;

        private float _originX = 18f;

        public PubElement Selected { get; set; }

        public PubCanvas(PubEditor owner)
        {
            _owner = owner;
            BackColor = Color.FromArgb(232, 236, 241);
            DoubleBuffered = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
            FitToPage();
        }

        public float PageScale { get { return _owner.Zoom; } }
        public PointF PageOrigin { get { return new PointF(_originX, 18f); } }

        public void FitToPage()
        {
            var p = _owner.Current;
            if (p == null) return;
            float s = _owner.Zoom;
            int avail = Parent != null ? Parent.ClientSize.Width : 800;
            int w = Math.Max(avail, (int)(p.Width * s) + 36);
            Size = new Size(w, (int)(p.Height * s) + 36);
            _originX = Math.Max(18f, (w - p.Width * s) / 2f);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var p = _owner.Current;
            if (p == null) return;
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float s = PageScale;
            var origin = PageOrigin;
            g.FillRectangle(new SolidBrush(Color.FromArgb(215, 222, 229)), origin.X + 4, origin.Y + 5, p.Width * s, p.Height * s);
            var state = g.Save();
            g.TranslateTransform(origin.X, origin.Y);
            PubRenderer.Draw(g, p, s);
            g.Restore(state);
            g.DrawRectangle(new Pen(Color.FromArgb(180, 190, 200)), origin.X, origin.Y, p.Width * s, p.Height * s);

            if (Selected != null && p.Elements.Contains(Selected))
            {
                var r = new RectangleF(origin.X + Selected.X * s, origin.Y + Selected.Y * s, Selected.W * s, Selected.H * s);
                using (var pen = new Pen(Color.FromArgb(47, 111, 237), 1.4f))
                {
                    pen.DashStyle = DashStyle.Dash;
                    g.DrawRectangle(pen, r.X, r.Y, r.Width, r.Height);
                }
                g.FillRectangle(Brushes.White, r.Right - 5, r.Bottom - 5, 10, 10);
                g.DrawRectangle(Pens.DodgerBlue, r.Right - 5, r.Bottom - 5, 10, 10);
            }
        }

        private PointF ToPage(Point pt)
        {
            return new PointF((pt.X - PageOrigin.X) / PageScale, (pt.Y - PageOrigin.Y) / PageScale);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            var p = _owner.Current; if (p == null) return;
            var pt = ToPage(e.Location);
            if (Selected != null)
            {
                var handle = new RectangleF(Selected.X + Selected.W - 12f / PageScale, Selected.Y + Selected.H - 12f / PageScale, 12f / PageScale, 12f / PageScale);
                if (handle.Contains(pt))
                {
                    _owner.BeginDragChange();
                    _resize = true;
                    _startW = Selected.W; _startH = Selected.H;
                    _dx = pt.X; _dy = pt.Y;
                    return;
                }
            }
            PubElement hit = null;
            for (int i = p.Elements.Count - 1; i >= 0; i--)
            {
                var el = p.Elements[i];
                if (new RectangleF(el.X, el.Y, el.W, el.H).Contains(pt)) { hit = el; break; }
            }
            Selected = hit;
            Invalidate();
            if (hit != null)
            {
                _owner.BeginDragChange();
                _drag = true;
                _dx = pt.X - hit.X; _dy = pt.Y - hit.Y;
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            var p = _owner.Current; if (p == null) return;
            if (_drag && Selected != null)
            {
                var pt = ToPage(e.Location);
                Selected.X = pt.X - _dx;
                Selected.Y = pt.Y - _dy;
                Invalidate();
                _owner.Changed();
            }
            else if (_resize && Selected != null)
            {
                var pt = ToPage(e.Location);
                Selected.W = Math.Max(20f, _startW + pt.X - _dx);
                Selected.H = Math.Max(16f, _startH + pt.Y - _dy);
                Invalidate();
                _owner.Changed();
            }
            else
            {
                if (Selected != null)
                {
                    var pt = ToPage(e.Location);
                    var handle = new RectangleF(Selected.X + Selected.W - 12f / PageScale, Selected.Y + Selected.H - 12f / PageScale, 12f / PageScale, 12f / PageScale);
                    Cursor = handle.Contains(pt) ? Cursors.SizeNWSE : (Selected != null ? Cursors.SizeAll : Cursors.Default);
                }
                else Cursor = Cursors.Default;
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _drag = false;
            _resize = false;
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (Selected != null) _owner.EditSelected();
        }
    }
}





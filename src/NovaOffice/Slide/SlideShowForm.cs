using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.Slide
{
    /// <summary>全屏放映：纯黑舞台、键盘翻页、点击前进；支持切换与对象动画时间轴。</summary>
    public class SlideShowForm : Form
    {
        private readonly Deck _deck;
        private int _index;
        private readonly Timer _anim;
        private readonly Timer _objTimer;
        private Bitmap _fromBmp;
        private Bitmap _toBmp;
        private float _progress = 1f;
        private SlideTransition _activeTransition;
        private RectangleF _target;

        private List<SlideAnim> _timeline = new List<SlideAnim>();
        private readonly HashSet<int> _revealed = new HashSet<int>();
        private int _nextAnim;
        private int _activeAnim = -1;
        private float _objT = 1f;
        private DateTime _pageStart = DateTime.UtcNow;
        private bool _animPending;

        public SlideShowForm(Deck deck, int start)
        {
            _deck = deck;
            _index = Math.Max(0, Math.Min(deck.Pages.Count - 1, start));

            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            KeyPreview = true;
            BackColor = Color.Black;
            DoubleBuffered = true;
            Cursor = Cursors.Default;

            var screen = Screen.FromPoint(Cursor.Position);
            Bounds = screen.Bounds;

            _anim = new Timer { Interval = 16 };
            _anim.Tick += delegate { OnAnimTick(); };
            _objTimer = new Timer { Interval = 16 };
            _objTimer.Tick += delegate { OnObjectAnimTick(); };
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Bounds = Screen.FromControl(this).Bounds;
            Activate();
            Focus();
            BeginPage();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Color.Black);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;

            float scale = Math.Min(ClientSize.Width / (float)Deck.SlideW, ClientSize.Height / (float)Deck.SlideH);
            float w = Deck.SlideW * scale, h = Deck.SlideH * scale;
            float x = (ClientSize.Width - w) / 2f, y = (ClientSize.Height - h) / 2f;
            var target = new RectangleF(x, y, w, h);
            _target = target;

            if (_anim.Enabled && _fromBmp != null && _toBmp != null)
            {
                PaintTransition(g, target);
            }
            else
            {
                try
                {
                    int activeEl = _activeAnim >= 0 && _activeAnim < _timeline.Count ? _timeline[_activeAnim].Element : -1;
                    AnimEffect fx = _activeAnim >= 0 && _activeAnim < _timeline.Count ? _timeline[_activeAnim].Effect : AnimEffect.None;
                    SlideRender.PaintSlide(g, _deck.Pages[_index], target, _revealed, activeEl, _objT, fx);
                }
                catch { }
            }

            string info = (_index + 1) + " / " + _deck.Pages.Count;
            if (_timeline.Count > 0) info += "   动画 " + Math.Min(_nextAnim, _timeline.Count) + "/" + _timeline.Count;
            var f = Theme.N(10f);
            var sz = g.MeasureString(info, f);
            using (var b = new SolidBrush(Color.FromArgb(150, 255, 255, 255)))
                g.DrawString(info, f, b, ClientSize.Width - sz.Width - 26, ClientSize.Height - sz.Height - 18);

            if (_index == 0)
            {
                using (var b = new SolidBrush(Color.FromArgb(90, 255, 255, 255)))
                    g.DrawString("← → 翻页    Esc 退出", Theme.N(9f), b, 26, ClientSize.Height - 30);
            }
        }

        private void PaintTransition(Graphics g, RectangleF target)
        {
            float p = Math.Max(0f, Math.Min(1f, _progress));
            if (_activeTransition == SlideTransition.Fade)
            {
                g.DrawImage(_fromBmp, target);
                using (var attrs = new ImageAttributes())
                {
                    var cm = new ColorMatrix { Matrix33 = p };
                    attrs.SetColorMatrix(cm, ColorMatrixFlag.Default, ColorAdjustType.Bitmap);
                    g.DrawImage(_toBmp, Rectangle.Round(target), 0, 0, _toBmp.Width, _toBmp.Height,
                        GraphicsUnit.Pixel, attrs);
                }
            }
            else if (_activeTransition == SlideTransition.Push)
            {
                var oldRect = new RectangleF(target.X - target.Width * p, target.Y, target.Width, target.Height);
                var newRect = new RectangleF(target.X + target.Width * (1f - p), target.Y, target.Width, target.Height);
                var clip = g.Clip;
                g.SetClip(target);
                g.DrawImage(_fromBmp, oldRect);
                g.DrawImage(_toBmp, newRect);
                g.Clip = clip;
            }
            else if (_activeTransition == SlideTransition.Wipe)
            {
                g.DrawImage(_fromBmp, target);
                var clip = g.Clip;
                g.SetClip(new RectangleF(target.X, target.Y, target.Width * p, target.Height));
                g.DrawImage(_toBmp, target);
                g.Clip = clip;
            }
            else
            {
                g.DrawImage(_toBmp, target);
            }
        }

        private void OnAnimTick()
        {
            _progress += 0.065f;
            if (_progress >= 1f)
            {
                _progress = 1f;
                _anim.Stop();
                DisposeFrames();
                if (_animPending)
                {
                    _animPending = false;
                    _pageStart = DateTime.UtcNow;
                    if (_timeline.Count > 0) _objTimer.Start();
                }
            }
            Invalidate();
        }

        private void DisposeFrames()
        {
            if (_fromBmp != null) { _fromBmp.Dispose(); _fromBmp = null; }
            if (_toBmp != null) { _toBmp.Dispose(); _toBmp = null; }
        }

        private Bitmap RenderPage(SlidePage page, int w, int h)
        {
            var bmp = new Bitmap(Math.Max(1, w), Math.Max(1, h), PixelFormat.Format32bppPArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                SlideRender.PaintSlide(g, page, new RectangleF(0, 0, bmp.Width, bmp.Height));
            }
            return bmp;
        }

        private void GoTo(int index)
        {
            index = Math.Max(0, Math.Min(_deck.Pages.Count - 1, index));
            if (index == _index) return;
            var transition = _deck.Pages[index].Transition;
            if (transition == SlideTransition.None || ClientSize.Width <= 0 || ClientSize.Height <= 0)
            {
                _index = index;
                BeginPage();
                Invalidate();
                return;
            }

            float scale = Math.Min(ClientSize.Width / (float)Deck.SlideW, ClientSize.Height / (float)Deck.SlideH);
            int w = Math.Max(1, (int)Math.Ceiling(Deck.SlideW * scale));
            int h = Math.Max(1, (int)Math.Ceiling(Deck.SlideH * scale));
            DisposeFrames();
            try
            {
                _fromBmp = RenderPage(_deck.Pages[_index], w, h);
                _toBmp = RenderPage(_deck.Pages[index], w, h);
            }
            catch
            {
                DisposeFrames();
                _index = index;
                BeginPage();
                Invalidate();
                return;
            }
            _activeTransition = transition;
            _index = index;
            BeginPage();
            if (_timeline.Count > 0)
            {
                _objTimer.Stop();
                _animPending = true;
            }
            _progress = 0f;
            _anim.Start();
            Invalidate();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            switch (e.KeyCode)
            {
                case Keys.Escape:
                    Close();
                    break;
                case Keys.Right:
                case Keys.Down:
                case Keys.Space:
                case Keys.PageDown:
                case Keys.Enter:
                    Next();
                    break;
                case Keys.Left:
                case Keys.Up:
                case Keys.Back:
                case Keys.PageUp:
                    Prev();
                    break;
                case Keys.Home:
                    GoTo(0);
                    break;
                case Keys.End:
                    GoTo(_deck.Pages.Count - 1);
                    break;
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left) Next();
            else if (e.Button == MouseButtons.Right) Prev();
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            Close();
        }

        private void BeginPage()
        {
            _objTimer.Stop();
            _timeline = new List<SlideAnim>(_deck.Pages[_index].Animations);
            _timeline.Sort(delegate (SlideAnim a, SlideAnim b) { return a.DelayMs.CompareTo(b.DelayMs); });
            _revealed.Clear();
            _nextAnim = 0;
            _activeAnim = -1;
            _objT = 1f;
            _pageStart = DateTime.UtcNow;
            _animPending = false;
            if (_timeline.Count > 0) _objTimer.Start();
            Invalidate();
        }

        private void StartAnim(int idx)
        {
            if (idx < 0 || idx >= _timeline.Count) return;
            _activeAnim = idx;
            _objT = 0f;
            var a = _timeline[idx];
            if (a.Effect == AnimEffect.None || a.DurationMs <= 0)
            {
                _revealed.Add(a.Element);
                _activeAnim = -1;
                _objT = 1f;
                _nextAnim = idx + 1;
            }
            else _nextAnim = idx + 1;
            Invalidate();
        }

        private void OnObjectAnimTick()
        {
            if (_index < 0 || _index >= _deck.Pages.Count) { _objTimer.Stop(); return; }
            var now = DateTime.UtcNow;
            if (_activeAnim >= 0)
            {
                var a = _timeline[_activeAnim];
                _objT += (float)(16.0 / Math.Max(50, a.DurationMs));
                if (_objT >= 1f)
                {
                    _objT = 1f;
                    _revealed.Add(a.Element);
                    _activeAnim = -1;
                }
                Invalidate();
                return;
            }

            if (_nextAnim < _timeline.Count)
            {
                var a = _timeline[_nextAnim];
                if ((now - _pageStart).TotalMilliseconds >= a.DelayMs)
                {
                    StartAnim(_nextAnim);
                    return;
                }
            }
            else
            {
                _objTimer.Stop();
            }
            Invalidate();
        }

        private bool AdvanceAnimation()
        {
            if (_activeAnim >= 0)
            {
                _revealed.Add(_timeline[_activeAnim].Element);
                _activeAnim = -1;
                _objT = 1f;
            }
            if (_nextAnim < _timeline.Count)
            {
                int idx = _nextAnim;
                _timeline[idx].DelayMs = 0;
                StartAnim(idx);
                _pageStart = DateTime.UtcNow;
                return true;
            }
            return false;
        }

        private void Next()
        {
            if (AdvanceAnimation()) return;
            if (_index < _deck.Pages.Count - 1)
                GoTo(_index + 1);
        }

        private void Prev()
        {
            if (_index > 0)
                GoTo(_index - 1);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _anim.Stop();
            _objTimer.Stop();
            DisposeFrames();
            _objTimer.Dispose();
            _anim.Dispose();
            base.OnFormClosed(e);
        }
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>PPT 图片精确尺寸：宽高、锁定比例、适应页面。</summary>
    public class PptImageSizeForm : NovaDialogForm
    {
        private readonly NumericUpDown _w, _h;
        private readonly CheckBox _lock;
        private bool _sync;
        private readonly float _aspect;

        public float ImageWidth { get { return (float)_w.Value; } }
        public float ImageHeight { get { return (float)_h.Value; } }

        private PptImageSizeForm(float w, float h)
            : base("图片大小", new Size(420, 246))
        {
            _aspect = h <= 0 ? 1f : w / h;
            Body.Controls.Add(new Label
            {
                Text = "修改图片显示宽高；勾选锁定后保持原始宽高比。",
                Location = new Point(18, 14), Size = new Size(380, 34), ForeColor = Theme.Muted
            });

            Body.Controls.Add(new Label { Text = "宽", Location = new Point(20, 68), Size = new Size(24, 18), ForeColor = Theme.Muted });
            _w = new NumericUpDown
            {
                Location = new Point(48, 64), Size = new Size(120, 24),
                Minimum = 16, Maximum = (decimal)Deck.SlideW, DecimalPlaces = 1, Increment = 5,
                Value = Clamp(w, 16f, Deck.SlideW)
            };
            Body.Controls.Add(_w);
            Body.Controls.Add(new Label { Text = "幻灯片单位", Location = new Point(168, 68), Size = new Size(76, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) });

            Body.Controls.Add(new Label { Text = "高", Location = new Point(20, 112), Size = new Size(24, 18), ForeColor = Theme.Muted });
            _h = new NumericUpDown
            {
                Location = new Point(48, 108), Size = new Size(120, 24),
                Minimum = 16, Maximum = (decimal)Deck.SlideH, DecimalPlaces = 1, Increment = 5,
                Value = Clamp(h, 16f, Deck.SlideH)
            };
            Body.Controls.Add(_h);
            Body.Controls.Add(new Label { Text = "幻灯片单位", Location = new Point(168, 112), Size = new Size(76, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) });

            _lock = new CheckBox
            {
                Text = "锁定宽高比", Location = new Point(48, 148), Size = new Size(140, 24),
                Checked = true, ForeColor = Theme.Ink, FlatStyle = FlatStyle.Flat
            };
            Body.Controls.Add(_lock);

            var fit = SecondaryButton("适应页面");
            fit.Location = new Point(250, 60);
            fit.Size = new Size(100, 32);
            fit.Click += delegate
            {
                float k = Math.Min(Deck.SlideW * 0.9f / Math.Max(1f, ImageWidth),
                    Deck.SlideH * 0.82f / Math.Max(1f, ImageHeight));
                SetDims(ImageWidth * k, ImageHeight * k);
            };
            Body.Controls.Add(fit);

            var reset = SecondaryButton("还原比例");
            reset.Location = new Point(250, 98);
            reset.Size = new Size(100, 32);
            reset.Click += delegate
            {
                if (_aspect <= 0) return;
                float iw = ImageWidth, ih = iw / _aspect;
                if (ih > Deck.SlideH) { ih = Deck.SlideH; iw = ih * _aspect; }
                SetDims(iw, ih);
            };
            Body.Controls.Add(reset);

            _w.ValueChanged += delegate
            {
                if (_sync || !_lock.Checked || _aspect <= 0) return;
                _sync = true;
                _h.Value = Clamp(ImageWidth / _aspect, 16f, Deck.SlideH);
                _sync = false;
            };
            _h.ValueChanged += delegate
            {
                if (_sync || !_lock.Checked || _aspect <= 0) return;
                _sync = true;
                _w.Value = Clamp(ImageHeight * _aspect, 16f, Deck.SlideW);
                _sync = false;
            };

            var ok = PrimaryButton("确定");
            ok.Location = new Point(Body.Width - 196, Body.Height - 46);
            ok.DialogResult = DialogResult.OK;
            Body.Controls.Add(ok);
            var cancel = SecondaryButton("取消");
            cancel.Location = new Point(Body.Width - 104, Body.Height - 46);
            cancel.DialogResult = DialogResult.Cancel;
            Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
        }

        private void SetDims(float w, float h)
        {
            _sync = true;
            _w.Value = Clamp(w, 16f, Deck.SlideW);
            _h.Value = Clamp(h, 16f, Deck.SlideH);
            _sync = false;
        }

        private static decimal Clamp(float v, float lo, float hi)
        {
            if (float.IsNaN(v)) return (decimal)lo;
            return (decimal)Math.Max(lo, Math.Min(hi, v));
        }

        public static bool Show(Form owner, float w, float h, out float ow, out float oh)
        {
            ow = w; oh = h;
            using (var dlg = new PptImageSizeForm(w, h))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return false;
                ow = dlg.ImageWidth; oh = dlg.ImageHeight;
                return true;
            }
        }
    }
}

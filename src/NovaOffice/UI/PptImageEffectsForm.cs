using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>PPT 图片效果：亮度、对比度、透明度、灰度、边框、阴影，带实时预览。</summary>
    public class PptImageEffectsForm : NovaDialogForm
    {
        private readonly NovaTrackBar _bright, _contrast, _alpha;
        private readonly Label _brightVal, _contrastVal, _alphaVal;
        private readonly CheckBox _gray, _shadow;
        private readonly NumericUpDown _border;
        private readonly Button _color;
        private readonly PreviewPanel _preview;
        private readonly Image _previewBase;
        private Image _previewFx;
        private Color _borderColor;
        private bool _ready;

        public ImageEffectSettings Result { get; private set; }

        private PptImageEffectsForm(Image source, ImageEffectSettings current)
            : base("图片效果", new Size(700, 454))
        {
            Result = current == null ? new ImageEffectSettings() : current.Clone();
            Result.Normalize();
            _borderColor = Result.BorderColor;

            Font = UiScale.UiFont(9.5f);
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label
            {
                Text = "调整后点击确定应用；预览使用当前图片，边框宽度单位为磅。",
                Location = new Point(18, 12), Size = new Size(640, 24), ForeColor = Theme.Muted
            });

            _bright = Slider(58, -100, 100, Result.Brightness, out _brightVal, "亮度");
            _contrast = Slider(104, -100, 100, Result.Contrast, out _contrastVal, "对比度");
            _alpha = Slider(150, 0, 100, Result.Transparency, out _alphaVal, "透明度");

            _gray = new CheckBox
            {
                Text = "灰度图片", Location = new Point(104, 196), Size = new Size(140, 24),
                Checked = Result.Grayscale, ForeColor = Theme.Ink, FlatStyle = FlatStyle.Flat
            };
            Body.Controls.Add(_gray);

            Body.Controls.Add(new Label { Text = "边框宽度", Location = new Point(24, 236), Size = new Size(74, 20), ForeColor = Theme.Muted });
            _border = new NumericUpDown
            {
                Location = new Point(104, 232), Size = new Size(92, 24),
                Minimum = 0, Maximum = 12, DecimalPlaces = 1, Increment = 0.5m,
                Value = Math.Max(0m, Math.Min(12m, (decimal)Result.BorderWidth))
            };
            Body.Controls.Add(_border);
            _color = new Button { Text = "边框颜色", Location = new Point(208, 230), Size = new Size(96, 28), BackColor = _borderColor, ForeColor = ContrastInk(_borderColor), FlatStyle = FlatStyle.Flat };
            _color.FlatAppearance.BorderSize = 1;
            _color.FlatAppearance.BorderColor = Theme.Line2;
            _color.Click += delegate
            {
                using (var dlg = new ColorDialog { Color = _borderColor, FullOpen = true })
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        _borderColor = dlg.Color;
                        _color.BackColor = dlg.Color;
                        _color.ForeColor = ContrastInk(dlg.Color);
                        UpdatePreview();
                    }
                }
            };
            Body.Controls.Add(_color);

            _shadow = new CheckBox
            {
                Text = "外阴影", Location = new Point(104, 270), Size = new Size(120, 24),
                Checked = Result.Shadow, ForeColor = Theme.Ink, FlatStyle = FlatStyle.Flat
            };
            Body.Controls.Add(_shadow);

            var reset = SecondaryButton("重置效果");
            reset.Location = new Point(24, 310);
            reset.Size = new Size(104, 32);
            reset.Click += delegate { ApplyDefaults(); };
            Body.Controls.Add(reset);

            _preview = new PreviewPanel
            {
                Location = new Point(356, 48), Size = new Size(318, 330),
                BackColor = Color.FromArgb(247, 249, 252)
            };
            _preview.Paint += delegate(object s, PaintEventArgs e) { PaintPreview(e.Graphics); };
            Body.Controls.Add(_preview);

            var ok = PrimaryButton("确定");
            ok.Location = new Point(Body.Width - 196, Body.Height - 46);
            ok.DialogResult = DialogResult.OK;
            ok.Click += delegate { Result = Build(); };
            var cancel = SecondaryButton("取消");
            cancel.Location = new Point(Body.Width - 104, Body.Height - 46);
            cancel.DialogResult = DialogResult.Cancel;
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;

            _previewBase = ImageEffects.FitForPreview(source, 286, 286);
            _bright.ValueChanged += delegate { SyncLabels(); UpdatePreview(); };
            _contrast.ValueChanged += delegate { SyncLabels(); UpdatePreview(); };
            _alpha.ValueChanged += delegate { SyncLabels(); UpdatePreview(); };
            _gray.CheckedChanged += delegate { UpdatePreview(); };
            _shadow.CheckedChanged += delegate { UpdatePreview(); };
            _border.ValueChanged += delegate { UpdatePreview(); };
            _ready = true;
            SyncLabels();
            UpdatePreview();
        }

        private NovaTrackBar Slider(int y, int min, int max, int value, out Label valueLabel, string text)
        {
            Body.Controls.Add(new Label { Text = text, Location = new Point(24, y + 4), Size = new Size(72, 20), ForeColor = Theme.Muted });
            var bar = new NovaTrackBar
            {
                Location = new Point(104, y - 2), Size = new Size(210, 28), SmallChange = 5
            };
            bar.Minimum = min;
            bar.Maximum = max;
            bar.Value = Math.Max(min, Math.Min(max, value));
            Body.Controls.Add(bar);
            valueLabel = new Label
            {
                Text = value.ToString(), Location = new Point(318, y + 4), Size = new Size(34, 20),
                TextAlign = ContentAlignment.MiddleRight, ForeColor = Theme.Ink
            };
            Body.Controls.Add(valueLabel);
            return bar;
        }

        private void SyncLabels()
        {
            _brightVal.Text = _bright.Value.ToString();
            _contrastVal.Text = _contrast.Value.ToString();
            _alphaVal.Text = _alpha.Value.ToString();
        }

        private void ApplyDefaults()
        {
            _bright.Value = 0;
            _contrast.Value = 0;
            _alpha.Value = 0;
            _gray.Checked = false;
            _shadow.Checked = false;
            _border.Value = 0;
            _borderColor = Color.White;
            _color.BackColor = Color.White;
            _color.ForeColor = Theme.Ink;
            SyncLabels();
            UpdatePreview();
        }

        private ImageEffectSettings Build()
        {
            var s = new ImageEffectSettings
            {
                Brightness = _bright.Value, Contrast = _contrast.Value, Transparency = _alpha.Value,
                Grayscale = _gray.Checked, Shadow = _shadow.Checked,
                BorderWidth = (int)Math.Round((float)_border.Value), BorderColor = _borderColor
            };
            s.Normalize();
            return s;
        }

        private void UpdatePreview()
        {
            if (!_ready) return;
            Image next = ImageEffects.Apply(_previewBase, _bright.Value, _contrast.Value, _alpha.Value, _gray.Checked);
            var old = _previewFx;
            _previewFx = ReferenceEquals(next, _previewBase) ? null : next;
            if (old != null) old.Dispose();
            _preview.Invalidate();
        }

        private void PaintPreview(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_preview.BackColor);
            var area = new Rectangle(10, 10, _preview.Width - 20, _preview.Height - 20);
            using (var p = new Pen(Color.FromArgb(218, 224, 232))) g.DrawRectangle(p, area);
            if (_previewBase == null) return;
            var img = _previewFx ?? _previewBase;
            float k = Math.Min(area.Width / (float)img.Width, area.Height / (float)img.Height);
            int w = Math.Max(1, (int)(img.Width * k));
            int h = Math.Max(1, (int)(img.Height * k));
            int x = area.X + (area.Width - w) / 2, y = area.Y + (area.Height - h) / 2;
            var r = new Rectangle(x, y, w, h);
            int borderW = (int)Math.Round((float)_border.Value);
            if (_shadow.Checked)
            {
                using (var sb = new SolidBrush(Color.FromArgb(46, 8, 12, 18)))
                    g.FillRectangle(sb, r.X + 7, r.Y + 7, r.Width, r.Height);
            }
            g.DrawImage(img, r);
            if (borderW > 0)
            {
                using (var pen = new Pen(_borderColor.A == 0 ? Color.White : _borderColor, Math.Max(1, borderW)))
                {
                    pen.Alignment = PenAlignment.Inset;
                    g.DrawRectangle(pen, r.X, r.Y, r.Width - 1, r.Height - 1);
                }
            }
        }

        private static Color ContrastInk(Color c)
        {
            int lum = (c.R * 299 + c.G * 587 + c.B * 114) / 1000;
            return lum < 128 ? Color.White : Theme.Ink;
        }

        public static bool Show(Form owner, Image source, ImageEffectSettings current, out ImageEffectSettings result)
        {
            result = current == null ? new ImageEffectSettings() : current.Clone();
            using (var dlg = new PptImageEffectsForm(source, current))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return false;
                result = dlg.Result;
                return true;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_previewFx != null) _previewFx.Dispose();
                if (_previewBase != null) _previewBase.Dispose();
            }
            base.Dispose(disposing);
        }

        private class PreviewPanel : Control
        {
            public PreviewPanel()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
            }
        }
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>PPT 图片裁剪：按四边百分比裁掉画面。</summary>
    public class PptImageCropForm : NovaDialogForm
    {
        private readonly NumericUpDown _left, _top, _right, _bottom;

        public float CropLeft { get { return (float)_left.Value / 100f; } }
        public float CropTop { get { return (float)_top.Value / 100f; } }
        public float CropRight { get { return (float)_right.Value / 100f; } }
        public float CropBottom { get { return (float)_bottom.Value / 100f; } }

        private PptImageCropForm(float l, float t, float r, float b)
            : base("图片裁剪", new Size(420, 214))
        {
            Body.Controls.Add(new Label
            {
                Text = "按百分比裁掉图片四边（0–48%），图片框位置保持不变。",
                Location = new Point(18, 14), Size = new Size(384, 36), ForeColor = Theme.Muted
            });

            _left = AddRow("左", 16, l, 56);
            _top = AddRow("上", 16, t, 100);
            _right = AddRow("右", 220, r, 56);
            _bottom = AddRow("下", 220, b, 100);

            var reset = SecondaryButton("还原");
            reset.Location = new Point(18, Body.Height - 46);
            reset.Click += delegate
            {
                _left.Value = 0; _top.Value = 0; _right.Value = 0; _bottom.Value = 0;
            };
            Body.Controls.Add(reset);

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

        private NumericUpDown AddRow(string caption, int x, float value, int y)
        {
            Body.Controls.Add(new Label { Text = caption, Location = new Point(x, y + 4), Size = new Size(30, 18), ForeColor = Theme.Muted });
            var n = new NumericUpDown
            {
                Location = new Point(x + 34, y),
                Size = new Size(96, 24),
                Minimum = 0, Maximum = 48, DecimalPlaces = 1, Increment = 0.5m,
                Value = Math.Max(0m, Math.Min(48m, (decimal)Math.Round(value * 100f, 1)))
            };
            Body.Controls.Add(n);
            Body.Controls.Add(new Label { Text = "%", Location = new Point(x + 134, y + 4), Size = new Size(20, 18), ForeColor = Theme.Muted });
            return n;
        }

        public static bool Show(Form owner, float l, float t, float r, float b, out float ol, out float ot, out float orr, out float ob)
        {
            ol = l; ot = t; orr = r; ob = b;
            using (var dlg = new PptImageCropForm(l, t, r, b))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return false;
                ol = dlg.CropLeft; ot = dlg.CropTop; orr = dlg.CropRight; ob = dlg.CropBottom;
                return true;
            }
        }
    }
}

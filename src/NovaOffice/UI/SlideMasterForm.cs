using System;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>母版占位符几何、字号与颜色设置。</summary>
    public class SlideMasterForm : NovaDialogForm
    {
        private readonly ComboBox _type;
        private readonly NumericUpDown _x, _y, _w, _h, _size;
        private readonly CheckBox _bold;
        private readonly Button _color;
        private Color _colorValue;
        private readonly SlideMaster _master;

        public SlideMaster Master { get { return _master; } }

        public SlideMasterForm(SlideMaster master)
            : base("母版占位符", new Size(520, 360))
        {
            _master = master == null ? SlideMaster.CreateDefault() : master.Clone();
            Text = "母版占位符";
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            Body.Controls.Add(new Label { Text = "占位符", Location = new Point(18, 18), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _type = new ComboBox { Location = new Point(84, 14), Size = new Size(170, 26), DropDownStyle = ComboBoxStyle.DropDownList };
            _type.Items.AddRange(new object[] { "title", "body", "footer", "slideNumber" });
            Body.Controls.Add(_type);

            AddNum("X", 18, 58, out _x); AddNum("Y", 188, 58, out _y);
            AddNum("宽", 18, 96, out _w); AddNum("高", 188, 96, out _h);
            _x.Maximum = 2000; _y.Maximum = 2000; _w.Maximum = 2000; _h.Maximum = 2000;

            Body.Controls.Add(new Label { Text = "字号", Location = new Point(18, 134), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _size = new NumericUpDown { Location = new Point(84, 130), Size = new Size(90, 24), Minimum = 6, Maximum = 120, DecimalPlaces = 1 };
            Body.Controls.Add(_size);
            _bold = new CheckBox { Text = "加粗", Location = new Point(190, 132), Size = new Size(80, 22) };
            Body.Controls.Add(_bold);

            Body.Controls.Add(new Label { Text = "颜色", Location = new Point(18, 172), Size = new Size(60, 18), ForeColor = Theme.Muted });
            _color = new Button { Location = new Point(84, 168), Size = new Size(100, 30) };
            _color.Click += (s, e) =>
            {
                using (var d = new ColorDialog { Color = _colorValue, FullOpen = true })
                    if (d.ShowDialog(this) == DialogResult.OK) { _colorValue = d.Color; _color.BackColor = d.Color; }
            };
            Body.Controls.Add(_color);

            Body.Controls.Add(new Label
            {
                Text = "占位符定义了标题、正文、页脚与页码的默认位置；主窗口「应用母版」会把它们生成为可编辑对象。",
                Location = new Point(18, 210), Size = new Size(470, 44), ForeColor = Theme.Muted
            });

            var ok = new Button { Text = "确定", Location = new Point(318, 312), Size = new Size(84, 30), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(412, 312), Size = new Size(84, 30), DialogResult = DialogResult.Cancel };
            Body.Controls.Add(ok); Body.Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;

            _type.SelectedIndexChanged += (s, e) => LoadType();
            _type.SelectedIndex = 0;
            ok.Click += (s, e) => SaveType();
        }

        private void AddNum(string label, int x, int y, out NumericUpDown box)
        {
            Body.Controls.Add(new Label { Text = label, Location = new Point(x, y + 4), Size = new Size(60, 18), ForeColor = Theme.Muted });
            box = new NumericUpDown { Location = new Point(x + 66, y), Size = new Size(84, 24), Minimum = -400, Maximum = 0 };
            Body.Controls.Add(box);
        }

        private MasterPlaceholder Current
        {
            get { return _master.Find((string)_type.SelectedItem); }
        }

        private void LoadType()
        {
            var p = Current;
            if (p == null) return;
            _x.Value = Clamp(p.X, _x.Minimum, _x.Maximum);
            _y.Value = Clamp(p.Y, _y.Minimum, _y.Maximum);
            _w.Value = Clamp(p.W, _w.Minimum, _w.Maximum);
            _h.Value = Clamp(p.H, _h.Minimum, _h.Maximum);
            _size.Value = Clamp(p.FontSize, _size.Minimum, _size.Maximum);
            _bold.Checked = p.Bold;
            _colorValue = p.Color;
            _color.BackColor = p.Color;
        }

        private void SaveType()
        {
            var p = Current;
            if (p == null) return;
            p.X = (float)_x.Value; p.Y = (float)_y.Value; p.W = (float)_w.Value; p.H = (float)_h.Value;
            p.FontSize = (float)_size.Value; p.Bold = _bold.Checked; p.Color = _colorValue;
        }

        private static decimal Clamp(float v, decimal min, decimal max)
        {
            if (v < (float)min) return min;
            if (v > (float)max) return max;
            return (decimal)v;
        }
    }
}

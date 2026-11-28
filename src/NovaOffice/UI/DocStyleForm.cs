using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Doc;

namespace NovaOffice.UI
{
    /// <summary>Word 段落样式：选择、应用、修改定义。</summary>
    public class DocStyleForm : NovaDialogForm
    {
        private readonly ListBox _list;
        private readonly TextBox _name;
        private readonly TextBox _font;
        private readonly NumericUpDown _size;
        private readonly CheckBox _bold;
        private readonly CheckBox _italic;
        private readonly NumericUpDown _after;
        private readonly Button _color;
        private Color _styleColor;
        private readonly List<DocStyle> _styles;
        private bool _loading;

        public bool ApplyRequested;
        public bool SaveDefinition;
        public string ApplyName { get; private set; }
        public DocStyle UpdatedStyle { get; private set; }

        public DocStyleForm(List<DocStyle> styles, string currentName)
            : base("段落样式", new Size(620, 420))
        {
            _styles = styles ?? new List<DocStyle>();
            Text = "段落样式";
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            _list = new ListBox { Location = new Point(16, 44), Size = new Size(200, 300), BorderStyle = BorderStyle.FixedSingle };
            foreach (var s in _styles) _list.Items.Add(s.Name);
            _list.SelectedIndexChanged += (s, e) => LoadSelected();
            Body.Controls.Add(new Label { Text = "内置样式", Location = new Point(16, 18), Size = new Size(180, 18), ForeColor = Theme.Muted });
            Body.Controls.Add(_list);

            Body.Controls.Add(new Label { Text = "名称", Location = new Point(238, 18), Size = new Size(50, 18), ForeColor = Theme.Muted });
            _name = new TextBox { Location = new Point(288, 14), Size = new Size(190, 24), BorderStyle = BorderStyle.FixedSingle };
            Body.Controls.Add(_name);

            Body.Controls.Add(new Label { Text = "字体", Location = new Point(238, 54), Size = new Size(50, 18), ForeColor = Theme.Muted });
            _font = new TextBox { Location = new Point(288, 50), Size = new Size(190, 24), BorderStyle = BorderStyle.FixedSingle };
            Body.Controls.Add(_font);

            Body.Controls.Add(new Label { Text = "字号", Location = new Point(238, 90), Size = new Size(50, 18), ForeColor = Theme.Muted });
            _size = new NumericUpDown { Location = new Point(288, 86), Size = new Size(90, 24), Minimum = 6, Maximum = 96, DecimalPlaces = 1, Increment = 0.5m };
            Body.Controls.Add(_size);

            Body.Controls.Add(new Label { Text = "段后", Location = new Point(238, 126), Size = new Size(50, 18), ForeColor = Theme.Muted });
            _after = new NumericUpDown { Location = new Point(288, 122), Size = new Size(90, 24), Minimum = 0, Maximum = 80, DecimalPlaces = 1, Increment = 1m };
            Body.Controls.Add(_after);

            _bold = new CheckBox { Text = "加粗", Location = new Point(238, 160), Size = new Size(78, 22) };
            _italic = new CheckBox { Text = "斜体", Location = new Point(322, 160), Size = new Size(78, 22) };
            Body.Controls.Add(_bold); Body.Controls.Add(_italic);

            _color = new Button { Text = "文字颜色", Location = new Point(406, 118), Size = new Size(90, 30) };
            _color.Click += (s, e) =>
            {
                using (var d = new ColorDialog { Color = _styleColor, FullOpen = true })
                    if (d.ShowDialog(this) == DialogResult.OK) { _styleColor = d.Color; _color.BackColor = d.Color; }
            };
            Body.Controls.Add(_color);

            Body.Controls.Add(new Label
            {
                Text = "「应用样式」把当前定义套用到选中段落；「保存定义」修改同名样式并同步所有使用该样式的段落。",
                Location = new Point(238, 200),
                Size = new Size(360, 56),
                ForeColor = Theme.Muted
            });

            var apply = new Button { Text = "应用样式", Location = new Point(300, 366), Size = new Size(96, 32) };
            var save = new Button { Text = "保存定义", Location = new Point(404, 366), Size = new Size(96, 32) };
            var cancel = new Button { Text = "取消", Location = new Point(508, 366), Size = new Size(96, 32), DialogResult = DialogResult.Cancel };
            apply.Click += (s, e) => { Commit(); ApplyRequested = true; ApplyName = _name.Text.Trim(); DialogResult = DialogResult.OK; };
            save.Click += (s, e) => { Commit(); SaveDefinition = true; UpdatedStyle = BuildStyle(); DialogResult = DialogResult.OK; };
            Body.Controls.Add(apply); Body.Controls.Add(save); Body.Controls.Add(cancel);
            CancelButton = cancel;

            int idx = 0;
            for (int i = 0; i < _styles.Count; i++)
                if (string.Equals(_styles[i].Name, currentName, StringComparison.OrdinalIgnoreCase)) { idx = i; break; }
            _list.SelectedIndex = idx;
        }

        private void LoadSelected()
        {
            if (_list.SelectedIndex < 0 || _list.SelectedIndex >= _styles.Count) return;
            _loading = true;
            var s = _styles[_list.SelectedIndex];
            _name.Text = s.Name;
            _font.Text = s.Font;
            _size.Value = Clamp(s.Size, _size.Minimum, _size.Maximum);
            _after.Value = Clamp(s.SpaceAfter, _after.Minimum, _after.Maximum);
            _bold.Checked = s.Bold;
            _italic.Checked = s.Italic;
            _styleColor = s.Color;
            _color.BackColor = s.Color;
            _loading = false;
        }

        private void Commit()
        {
            if (_list.SelectedIndex < 0 || _list.SelectedIndex >= _styles.Count) return;
            var s = _styles[_list.SelectedIndex];
            var edited = BuildStyle();
            s.Name = edited.Name;
            s.Font = edited.Font;
            s.Size = edited.Size;
            s.Bold = edited.Bold;
            s.Italic = edited.Italic;
            s.Color = edited.Color;
            s.SpaceAfter = edited.SpaceAfter;
            s.Align = edited.Align;
            _list.Items[_list.SelectedIndex] = s.Name;
        }

        private DocStyle BuildStyle()
        {
            var raw = _list.SelectedIndex >= 0 && _list.SelectedIndex < _styles.Count ? _styles[_list.SelectedIndex] : null;
            string name = _name.Text.Trim();
            if (name.Length == 0) name = raw == null ? "正文" : raw.Name;
            return new DocStyle
            {
                Id = raw == null ? "NOVA1" : raw.Id,
                Name = name,
                Font = string.IsNullOrWhiteSpace(_font.Text) ? Theme.UiFamily : _font.Text.Trim(),
                Size = (float)_size.Value,
                Bold = _bold.Checked,
                Italic = _italic.Checked,
                Color = _styleColor,
                SpaceAfter = (float)_after.Value,
                Align = raw == null ? HAlign.Left : raw.Align
            };
        }

        private static decimal Clamp(float v, decimal min, decimal max)
        {
            if (v < (float)min) return min;
            if (v > (float)max) return max;
            return (decimal)v;
        }
    }
}

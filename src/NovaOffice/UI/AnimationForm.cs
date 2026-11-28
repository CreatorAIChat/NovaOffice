using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using NovaOffice.Core;
using NovaOffice.Slide;

namespace NovaOffice.UI
{
    /// <summary>对象动画时间轴：对象 / 效果 / 延迟 / 时长，按行排序依次播放。</summary>
    public class AnimationForm : NovaDialogForm
    {
        private readonly DataGridView _grid;
        private readonly SlidePage _page;

        private AnimationForm(SlidePage page)
            : base("动画时间轴", new Size(720, 500), true, new Size(640, 374))
        {
            _page = page;
            Text = "动画时间轴";
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            var hint = new Label
            {
                Text = "按延迟时间依次播放；同一页内先播延迟小的动画。可在放映时按 → 逐个触发。",
                Location = new Point(16, 12), Size = new Size(688, 20), ForeColor = Theme.Muted,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            Body.Controls.Add(hint);

            _grid = new DataGridView
            {
                Location = new Point(16, 40),
                Size = new Size(688, 388),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                EditMode = DataGridViewEditMode.EditOnEnter
            };
            _grid.Columns.Add(new DataGridViewComboBoxColumn { Name = "obj", HeaderText = "对象", FillWeight = 34 });
            _grid.Columns.Add(new DataGridViewComboBoxColumn { Name = "effect", HeaderText = "效果", FillWeight = 22 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "delay", HeaderText = "延迟 (ms)", FillWeight = 22 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "dur", HeaderText = "时长 (ms)", FillWeight = 22 });
            var objCol = (DataGridViewComboBoxColumn)_grid.Columns["obj"];
            for (int i = 0; i < page.Elements.Count; i++) objCol.Items.Add(ElementLabel(page.Elements[i], i));
            var effCol = (DataGridViewComboBoxColumn)_grid.Columns["effect"];
            effCol.Items.AddRange(new object[] { "淡入", "左侧飞入", "底部飞入", "缩放进入", "无" });
            Body.Controls.Add(_grid);

            var add = new Button { Text = "添加动画", Location = new Point(16, 440), Size = new Size(96, 34), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
            var del = new Button { Text = "删除", Location = new Point(118, 440), Size = new Size(78, 34), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
            var up = new Button { Text = "上移", Location = new Point(202, 440), Size = new Size(70, 34), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
            var down = new Button { Text = "下移", Location = new Point(278, 440), Size = new Size(70, 34), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
            var ok = new Button { Text = "保存时间轴", Location = new Point(512, 440), Size = new Size(100, 34), Anchor = AnchorStyles.Bottom | AnchorStyles.Right, DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(618, 440), Size = new Size(86, 34), Anchor = AnchorStyles.Bottom | AnchorStyles.Right, DialogResult = DialogResult.Cancel };
            Body.Controls.Add(add); Body.Controls.Add(del); Body.Controls.Add(up); Body.Controls.Add(down); Body.Controls.Add(ok); Body.Controls.Add(cancel);

            add.Click += (s, e) => AddRow(page.Elements.Count > 0 ? 0 : -1, AnimEffect.Fade, NextDelay(), 600);
            del.Click += (s, e) => { if (_grid.CurrentRow != null) _grid.Rows.Remove(_grid.CurrentRow); };
            up.Click += (s, e) => MoveRow(-1);
            down.Click += (s, e) => MoveRow(1);
            AcceptButton = ok;
            CancelButton = cancel;

            foreach (var a in page.Animations) AddRow(a.Element, a.Effect, a.DelayMs, a.DurationMs);
            if (_grid.Rows.Count == 0 && page.Elements.Count > 0) AddRow(0, AnimEffect.Fade, 0, 600);
        }

        private int NextDelay()
        {
            int max = 0;
            foreach (DataGridViewRow r in _grid.Rows)
            {
                int d = 0;
                if (r.Cells["delay"].Value != null) int.TryParse(r.Cells["delay"].Value.ToString(), out d);
                if (d > max) max = d;
            }
            return max + 500;
        }

        private static string ElementLabel(ShEle e, int i)
        {
            string kind;
            switch (e.Kind)
            {
                case ShKind.Text: kind = "文本"; break;
                case ShKind.Rect: kind = "矩形"; break;
                case ShKind.Ellipse: kind = "椭圆"; break;
                case ShKind.Line: kind = "直线"; break;
                case ShKind.Image: kind = "图片"; break;
                case ShKind.Chart: kind = "图表"; break;
                default: kind = "对象"; break;
            }
            string text = (e.Text ?? "").Replace("\r", " ").Replace("\n", " ").Trim();
            if (e.Kind == ShKind.Chart && !string.IsNullOrEmpty(e.ChartTitle)) text = e.ChartTitle;
            if (text.Length > 18) text = text.Substring(0, 18) + "…";
            return (i + 1) + " · " + kind + (text.Length > 0 ? "：" + text : "");
        }

        private void AddRow(int element, AnimEffect effect, int delay, int duration)
        {
            if (_grid.Columns["obj"].Index < 0) return;
            int idx = _grid.Rows.Add();
            var row = _grid.Rows[idx];
            var objCol = (DataGridViewComboBoxColumn)_grid.Columns["obj"];
            if (objCol.Items.Count > 0)
                row.Cells["obj"].Value = objCol.Items[Math.Max(0, Math.Min(element, objCol.Items.Count - 1))];
            row.Cells["effect"].Value = EffectName(effect);
            row.Cells["delay"].Value = delay.ToString();
            row.Cells["dur"].Value = duration.ToString();
        }

        private void MoveRow(int delta)
        {
            if (_grid.CurrentRow == null) return;
            int i = _grid.CurrentRow.Index, j = i + delta;
            if (j < 0 || j >= _grid.Rows.Count) return;
            var row = _grid.Rows[i];
            _grid.Rows.RemoveAt(i);
            _grid.Rows.Insert(j, row);
            _grid.CurrentCell = _grid.Rows[j].Cells[0];
        }

        private static string EffectName(AnimEffect e)
        {
            switch (e)
            {
                case AnimEffect.FlyLeft: return "左侧飞入";
                case AnimEffect.FlyUp: return "底部飞入";
                case AnimEffect.Zoom: return "缩放进入";
                case AnimEffect.None: return "无";
                default: return "淡入";
            }
        }

        private static AnimEffect ParseEffect(string s)
        {
            switch (s)
            {
                case "左侧飞入": return AnimEffect.FlyLeft;
                case "底部飞入": return AnimEffect.FlyUp;
                case "缩放进入": return AnimEffect.Zoom;
                case "无": return AnimEffect.None;
                default: return AnimEffect.Fade;
            }
        }

        private List<SlideAnim> Result()
        {
            var list = new List<SlideAnim>();
            foreach (DataGridViewRow r in _grid.Rows)
            {
                if (r.IsNewRow) continue;
                string obj = r.Cells["obj"].Value == null ? "" : r.Cells["obj"].Value.ToString();
                int element = 0;
                int dash = obj.IndexOf(' ');
                if (dash > 0) int.TryParse(obj.Substring(0, dash), out element);
                element = Math.Max(0, element - 1);
                if (element >= _page.Elements.Count) continue;
                int delay = 0, dur = 600;
                int.TryParse(Convert.ToString(r.Cells["delay"].Value), out delay);
                int.TryParse(Convert.ToString(r.Cells["dur"].Value), out dur);
                if (delay < 0) delay = 0;
                if (dur < 100) dur = 100;
                var effect = ParseEffect(Convert.ToString(r.Cells["effect"].Value));
                if (effect == AnimEffect.None) continue;
                list.Add(new SlideAnim
                {
                    Element = element,
                    Effect = effect,
                    DelayMs = delay,
                    DurationMs = dur
                });
            }
            list.Sort((a, b) => a.DelayMs.CompareTo(b.DelayMs));
            return list;
        }

        public static DialogResult Show(IWin32Window owner, SlidePage page, out List<SlideAnim> animations)
        {
            using (var f = new AnimationForm(page))
            {
                var r = f.ShowDialog(owner);
                animations = f.Result();
                return r;
            }
        }
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;

namespace NovaOffice.Core
{
    /// <summary>带内建提示文案的单行 TextBox：不依赖额外 Label，也不影响输入与 IME。</summary>
    public class CueTextBox : TextBox
    {
        public string Cue { get; set; }
        public Color CueColor { get; set; }

        public CueTextBox()
        {
            CueColor = Color.FromArgb(132, 140, 151);
            BorderStyle = BorderStyle.None;
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == 0x000F) DrawCueGdi();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            DrawCue(e.Graphics);
        }

        private void DrawCueGdi()
        {
            if (TextLength != 0 || string.IsNullOrEmpty(Cue)) return;
            try
            {
                using (var g = Graphics.FromHwnd(Handle)) DrawCue(g);
            }
            catch { }
        }

        private void DrawCue(Graphics g)
        {
            if (TextLength != 0 || string.IsNullOrEmpty(Cue)) return;
            var r = ClientRectangle;
            r.X += 2;
            TextRenderer.DrawText(g, Cue, Font, r, CueColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }
    }
}

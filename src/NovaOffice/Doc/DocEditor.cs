using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.Doc
{
    internal class UndoStack
    {
        private readonly List<byte[]> _undo = new List<byte[]>();
        private readonly List<byte[]> _redo = new List<byte[]>();
        private const int Limit = 40;

        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }

        public void Record(byte[] state)
        {
            if (state == null) return;
            _undo.Add(state);
            if (_undo.Count > Limit) _undo.RemoveAt(0);
            _redo.Clear();
        }

        public byte[] Undo(byte[] current)
        {
            if (_undo.Count == 0) return null;
            var state = _undo[_undo.Count - 1];
            _undo.RemoveAt(_undo.Count - 1);
            _redo.Add(current);
            return state;
        }

        public byte[] Redo(byte[] current)
        {
            if (_redo.Count == 0) return null;
            var state = _redo[_redo.Count - 1];
            _redo.RemoveAt(_redo.Count - 1);
            _undo.Add(current);
            return state;
        }

        public void Clear()
        {
            _undo.Clear();
            _redo.Clear();
        }
    }

    /// <summary>文字文档编辑器：自绘分页纸面、光标、选择、IME 定位与富文本编辑。</summary>
    public class DocEditor : Control, IEditor
    {
        private DocModel _model = DocModel.CreateBlank();
        private readonly DocLayout _layout = new DocLayout();
        private readonly Dictionary<DImage, Image> _imgCache = new Dictionary<DImage, Image>();
        private bool _layoutDirty = true;
        private int _caret;
        private int _anchor;
        private bool _dragSelect;
        private bool _dragScroll;
        private int _scroll;
        private float _zoom = 1f;
        private const int PadTop = 26;
        private readonly Timer _blink;
        private bool _caretOn = true;
        private bool _dirty;
        private bool _trackChanges;
        private readonly UndoStack _undo = new UndoStack();
        private int _lastEditTick;
        private DRun _pending = new DRun();
        private int _caretScreenY;
        private int _caretScreenX;
        private Rectangle _lastCaretRect;
        private string _title = "未命名文档";
        private DTable _editTable;
        private DLine _editTableLine;
        private int _editRow;
        private int _editCol;
        private int _editPos;

        public DocEditor()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = Theme.Stage;
            TabStop = true;
            Font = Theme.F(10f);

            _blink = new Timer { Interval = 540 };
            _blink.Tick += (s, e) =>
            {
                _caretOn = !_caretOn;
                if (Focused) InvalidateCaret();
            };
            _blink.Start();
        }

        public EditorKind Kind { get { return EditorKind.Doc; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty; } }
        public bool CanUndo { get { return _undo.CanUndo; } }
        public bool CanRedo { get { return _undo.CanRedo; } }
        public string SuggestedExt { get { return ".docx"; } }
        public string DefaultFileName { get { return Lang.S("未命名文档"); } }
        public DocModel Model { get { return _model; } }

        public event EventHandler StateChanged;

        public string StatusInfo
        {
            get
            {
                EnsureLayout();
                var line = _layout.FindLine(_caret, false);
                int page = line == null ? 1 : line.Page + 1;
                if (_editTable != null)
                    return Lang.F("第 {0} / {1} 页   ·   表格 {2}×{3}   第 {4} 行第 {5} 列",
                        page, _layout.Pages, _editTable.Rows, _editTable.Cols, _editRow + 1, _editCol + 1);
                int tables = 0;
                foreach (var p in _model.Paras) if (p.Table != null) tables++;
                return Lang.F("第 {0} / {1} 页   ·   {2} 字", page, _layout.Pages, _model.CharCount)
                       + (tables > 0 ? Lang.F("   ·   {0} 个表格", tables) : "");
            }
        }

        public void NewBlank()
        {
            _model = DocModel.CreateBlank();
            _title = "未命名文档";
            _model.Title = _title;
            _caret = 0;
            _anchor = 0;
            _scroll = 0;
            _dirty = false;
            _undo.Clear();
            _layoutDirty = true;
            _pending = new DRun();
            _editTable = null;
            _editTableLine = null;
            RaiseState();
            Invalidate();
        }

        public void LoadFile(string path)
        {
            _model = DocxIO.Load(path);
            _title = System.IO.Path.GetFileNameWithoutExtension(path);
            _model.Title = _title;
            _caret = 0;
            _anchor = 0;
            _scroll = 0;
            _dirty = false;
            _undo.Clear();
            _layoutDirty = true;
            _pending = _model.StyleAt(0);
            _editTable = null;
            _editTableLine = null;
            RaiseState();
            Invalidate();
        }

        public void SaveTo(string path)
        {
            _model.Normalize();
            DocxIO.Save(_model, path);
            _dirty = false;
            RaiseState();
        }

        public void SetTitle(string title)
        {
            _title = title ?? "未命名文档";
            _model.Title = _title;
        }

        public void Undo()
        {
            byte[] state = null;
            try { state = _undo.Undo(DocxIO.ToBytes(_model)); } catch { }
            if (state == null) return;
            Restore(state);
        }

        public void Redo()
        {
            byte[] state = null;
            try { state = _undo.Redo(DocxIO.ToBytes(_model)); } catch { }
            if (state == null) return;
            Restore(state);
        }

        private void Restore(byte[] bytes)
        {
            string t = _model.Title;
            try { _model = DocxIO.FromBytes(bytes); } catch { return; }
            _model.Title = t;
            _editTable = null;
            _editTableLine = null;
            _layoutDirty = true;
            _caret = Math.Min(_caret, _model.Length);
            _anchor = Math.Min(_anchor, _model.Length);
            _dirty = true;
            _pending = _model.StyleAt(_caret);
            EnsureLayout();
            EnsureCaretVisible();
            RaiseState();
            Invalidate();
        }

        public void ZoomIn() { SetZoom(_zoom + 0.1f); }
        public void ZoomOut() { SetZoom(_zoom - 0.1f); }
        public void ResetZoom() { SetZoom(1f); }
        public void MarkDirty() { _dirty = true; RaiseState(); Invalidate(); }

        private void SetZoom(float z)
        {
            _zoom = Math.Max(0.5f, Math.Min(2.0f, z));
            Invalidate();
            RaiseState();
        }

        // ---------------- 排版 ----------------

        private void EnsureLayout()
        {
            if (!_layoutDirty) return;
            using (var g = CreateGraphics())
            {
                _layout.Build(_model, g);
            }
            _layoutDirty = false;
            ClampScroll();
        }

        private float PageSpan { get { return DocLayout.PageH * _zoom + DocLayout.Gap * _zoom; } }

        private float PageLeft
        {
            get
            {
                float w = DocLayout.PageW * _zoom;
                float x = (Width - w) / 2f;
                return Math.Max(18f, x);
            }
        }

        private float TotalContentHeight
        {
            get
            {
                EnsureLayout();
                return _layout.Pages * PageSpan + PadTop * 2;
            }
        }

        private int MaxScroll
        {
            get { return (int)Math.Max(0, TotalContentHeight - Height); }
        }

        private void ClampScroll()
        {
            _scroll = Math.Max(0, Math.Min(MaxScroll, _scroll));
        }

        // ---------------- 绘制 ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.Clear(Theme.Stage);
            EnsureLayout();

            float z = _zoom;
            float pw = DocLayout.PageW * z;
            float ph = DocLayout.PageH * z;
            float px = PageLeft;
            float span = PageSpan;

            for (int page = 0; page < _layout.Pages; page++)
            {
                float py = PadTop - _scroll + page * span;
                if (py > Height || py + ph < 0) continue;

                var pageRect = new RectangleF(px, py, pw, ph);
                Theme.Shadow(g, pageRect, 2, 8, 45);
                using (var b = new SolidBrush(Color.White))
                    g.FillRectangle(b, pageRect);
                using (var pen = new Pen(Color.FromArgb(206, 210, 217)))
                    g.DrawRectangle(pen, pageRect.X, pageRect.Y, pageRect.Width, pageRect.Height);

                var state = g.Save();
                g.TranslateTransform(px + DocLayout.Margin * z, py + DocLayout.Margin * z);
                g.ScaleTransform(z, z);
                DrawPageChrome(g, page);
                g.SetClip(new RectangleF(0, 0, DocLayout.ContentW, DocLayout.ContentH));
                DrawPageContent(g, page);
                g.Restore(state);

                Theme.UiText(g, (page + 1) + " / " + _layout.Pages, Theme.N(7.5f), Color.FromArgb(150, 156, 165),
                    new Rectangle((int)px, (int)(py + ph + 2), (int)pw, 18),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }

            DrawScrollbar(g);
        }

        private void DrawPageChrome(Graphics g, int page)
        {
            int secIndex = _layout.SectionOfPage(page);
            var sec = _model.Sections.Count == 0 ? new DocSection() : _model.Sections[Math.Max(0, Math.Min(_model.Sections.Count - 1, secIndex))];
            string header = PageToken(sec.HeaderText, page + 1, _layout.Pages);
            string footer = PageToken(sec.FooterText, page + 1, _layout.Pages);
            var font = DocFonts.Get(Theme.UiFamily, 9f, FontStyle.Regular);
            Color color = Color.FromArgb(125, 132, 142);
            var fmt = new StringFormat(StringFormat.GenericTypographic)
            {
                Trimming = StringTrimming.EllipsisCharacter,
                FormatFlags = StringFormatFlags.NoWrap
            };
            if (!string.IsNullOrEmpty(header))
            {
                using (var b = new SolidBrush(color))
                    g.DrawString(header, font, b, new RectangleF(0, -DocLayout.Margin + 16, DocLayout.ContentW, DocLayout.Margin - 22), fmt);
            }
            if (!string.IsNullOrEmpty(footer))
            {
                using (var b = new SolidBrush(color))
                    g.DrawString(footer, font, b, new RectangleF(0, DocLayout.ContentH + 20, DocLayout.ContentW * 0.72f, DocLayout.Margin - 22), fmt);
            }
            if (sec.PageNumbers && !PageTokenExists(sec.FooterText))
            {
                var right = new StringFormat(fmt) { Alignment = StringAlignment.Far };
                using (var b = new SolidBrush(color))
                    g.DrawString("第 " + (page + 1) + " / " + _layout.Pages + " 页", font, b,
                        new RectangleF(0, DocLayout.ContentH + 20, DocLayout.ContentW, DocLayout.Margin - 22), right);
            }
        }

        private static string PageToken(string text, int page, int pages)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("{page}", page.ToString())
                       .Replace("{pages}", pages.ToString())
                       .Replace("{页码}", page.ToString())
                       .Replace("{总页数}", pages.ToString());
        }

        private static bool PageTokenExists(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return text.IndexOf("{page}", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("{pages}", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("{页码}", StringComparison.OrdinalIgnoreCase) >= 0
                || text.IndexOf("{总页数}", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private bool HasComment(int p)
        {
            foreach (var c in _model.Comments)
                if (p >= c.P1 && p <= c.P2) return true;
            return false;
        }

        private void DrawPageContent(Graphics g, int page)
        {
            int selStart = Math.Min(_anchor, _caret);
            int selEnd = Math.Max(_anchor, _caret);
            bool hasSel = selEnd > selStart;

            using (var selBrush = new SolidBrush(Color.FromArgb(78, 74, 134, 255)))
            {
                for (int i = 0; i < _layout.Lines.Count; i++)
                {
                    var line = _layout.Lines[i];
                    if (line.Page != page) continue;
                    float ly = line.Y - page * DocLayout.ContentH;

                    if (line.Table != null)
                    {
                        DrawTable(g, line, ly);
                        continue;
                    }
                    if (line.Image != null)
                    {
                        DrawDocImage(g, line, ly);
                        continue;
                    }

                    if (line.Bullet && line.IsFirstOfPara)
                    {
                        using (var b = new SolidBrush(Theme.Ink))
                            g.FillEllipse(b, 10, ly + line.H * 0.38f, 6, 6);
                    }
                    if (HasComment(line.P))
                    {
                        using (var b = new SolidBrush(Color.FromArgb(235, 255, 249, 196)))
                            g.FillRectangle(b, -2, ly, DocLayout.ContentW + 4, line.H);
                    }

                    int gs = _layout.ParaGlobalStart(line);
                    if (hasSel && selEnd > gs && selStart < gs + (line.CE - line.CS))
                    {
                        int a = Math.Max(selStart - gs, 0);
                        int b2 = Math.Min(selEnd - gs, line.CE - line.CS);
                        float sx = _layout.XAt(line, gs + a);
                        float ex = _layout.XAt(line, gs + b2);
                        if (b2 >= line.CE - line.CS) ex = line.X1;
                        if (ex < sx + 2) ex = sx + 2;
                        g.FillRectangle(selBrush, sx, ly + 1, ex - sx, line.H - 2);
                    }

                    DrawLineText(g, line, ly);
                }
            }

            if (Focused && _caretOn && _editTable == null)
            {
                var line = _layout.FindLine(_caret, false);
                if (line != null && line.Page == page)
                {
                    float ly = line.Y - page * DocLayout.ContentH;
                    float x = _layout.XAt(line, _caret);
                    using (var b = new SolidBrush(Theme.Ink))
                        g.FillRectangle(b, x, ly + 1, 1.3f, line.H - 2);
                }
            }
        }

        private void DrawDocImage(Graphics g, DLine line, float ly)
        {
            Image img;
            if (!_imgCache.TryGetValue(line.Image, out img))
            {
                try { img = Image.FromStream(new System.IO.MemoryStream(line.Image.Data)); }
                catch { img = null; }
                _imgCache[line.Image] = img;
            }
            if (img == null) return;
            var old = g.InterpolationMode;
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.DrawImage(img, new RectangleF(0, ly, DocLayout.ContentW, line.H));
            g.InterpolationMode = old;
            using (var pen = new Pen(Color.FromArgb(210, 216, 224)))
                g.DrawRectangle(pen, 0, ly, DocLayout.ContentW, line.H);
        }

        private void DrawTable(Graphics g, DLine line, float ly)
        {
            var t = line.Table;
            float totalW = DocLayout.ContentW;
            for (int r = 0; r < t.Rows; r++)
            {
                float rh = t.RowHeight(r);
                float top = ly + t.RowTop(r);
                for (int c = 0; c < t.Cols; c++)
                {
                    float cw = totalW / t.Cols;
                    float x = c * cw;
                    var cell = new RectangleF(x, top, cw, rh);

                    using (var bg = new SolidBrush(r == 0 ? Color.FromArgb(238, 242, 247) : Color.White))
                        g.FillRectangle(bg, cell);

                    using (var pen = new Pen(Color.FromArgb(201, 208, 217), 1f))
                        g.DrawRectangle(pen, cell.X, cell.Y, cell.Width, cell.Height);

                    bool active = _editTable == t && _editRow == r && _editCol == c;
                    if (active)
                    {
                        using (var pen = new Pen(Theme.Accent, 2f))
                            g.DrawRectangle(pen, cell.X + 1, cell.Y + 1, cell.Width - 2, cell.Height - 2);
                    }

                    var font = DocFonts.Get(Theme.UiFamily, 10.5f, r == 0 ? FontStyle.Bold : FontStyle.Regular);
                    var fmt = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter };
                    var textRect = new RectangleF(cell.X + DTable.CellPad, cell.Y, Math.Max(0, cell.Width - DTable.CellPad * 2), cell.Height);
                    var state = g.Save();
                    g.SetClip(new RectangleF(cell.X + 2, cell.Y + 1, Math.Max(0, cell.Width - 4), Math.Max(0, cell.Height - 2)));
                    using (var br = new SolidBrush(Theme.Text))
                        g.DrawString(t.Get(r, c), font, br, textRect, fmt);
                    g.Restore(state);

                    if (active && Focused && _caretOn)
                    {
                        string s = t.Get(r, c);
                        int pos = Math.Max(0, Math.Min(s.Length, _editPos));
                        float cx = textRect.X + g.MeasureString(s.Substring(0, pos), font, 1000, StringFormat.GenericTypographic).Width;
                        if (cx > cell.Right - 4) cx = cell.Right - 4;
                        using (var caret = new SolidBrush(Theme.Text))
                            g.FillRectangle(caret, cx, cell.Y + 7, 1.4f, cell.Height - 14);

                        float dz = _zoom;
                        _lastCaretRect = new Rectangle(
                            (int)(PageLeft + (DocLayout.Margin + cx) * dz) - 4,
                            (int)(PadTop - _scroll + line.Page * PageSpan + (DocLayout.Margin + cell.Y + 7) * dz) - 4,
                            10, (int)((cell.Height - 14) * dz) + 8);
                    }
                }
            }
        }

        private void DrawLineText(Graphics g, DLine line, float ly)
        {
            var para = _model.Paras[line.P];
            if (line.Justified)
            {
                foreach (var ch in line.Chars)
                {
                    if (ch.Run < 0 || ch.Run >= para.Runs.Count) continue;
                    var run = para.Runs[ch.Run];
                    if (ch.C < 0 || ch.C >= run.Text.Length) continue;
                    var font = run.GetFont();
                    float fh = font.GetHeight(g);
                    float y = ly + Math.Max(0, (line.H - fh) / 2f);
                    Color drawColor = run.Revision == RevisionKind.Delete ? Color.FromArgb(196, 58, 58)
                        : (run.Revision == RevisionKind.Insert ? Color.FromArgb(36, 92, 190) : run.Color);
                    if (run.Highlight.A > 0)
                        using (var hb = new SolidBrush(run.Highlight))
                            g.FillRectangle(hb, ch.X - 1, y - 1, ch.W + 2, fh + 2);
                    using (var brush = new SolidBrush(drawColor))
                        g.DrawString(run.Text.Substring(ch.C, 1), font, brush, ch.X, y, StringFormat.GenericTypographic);
                    if (run.Revision != RevisionKind.None)
                        DrawRevisionMark(g, run, new RectangleF(ch.X, y, ch.W, fh));
                }
                return;
            }

            int idx = 0;
            while (idx < line.Chars.Count)
            {
                int runIndex = line.Chars[idx].Run;
                int start = idx;
                while (idx < line.Chars.Count && line.Chars[idx].Run == runIndex) idx++;
                int charStart = line.Chars[start].C;
                int count = line.Chars[idx - 1].C - charStart + 1;
                if (runIndex < 0 || runIndex >= para.Runs.Count) continue;
                var run = para.Runs[runIndex];
                if (charStart < 0 || charStart + count > run.Text.Length) continue;
                string text = run.Text.Substring(charStart, count);
                if (text.Length == 0) continue;

                float x = line.Chars[start].X;
                var font = run.GetFont();
                float fh = font.GetHeight(g);
                float y = ly + Math.Max(0, (line.H - fh) / 2f);
                Color drawColor = run.Revision == RevisionKind.Delete ? Color.FromArgb(196, 58, 58)
                    : (run.Revision == RevisionKind.Insert ? Color.FromArgb(36, 92, 190) : run.Color);
                float w = 0;
                for (int k = start; k < idx; k++) w += line.Chars[k].W;
                if (run.Highlight.A > 0)
                    using (var hb = new SolidBrush(run.Highlight))
                        g.FillRectangle(hb, x - 1, y - 1, w + 2, fh + 2);
                using (var brush = new SolidBrush(drawColor))
                    g.DrawString(text, font, brush, x, y, StringFormat.GenericTypographic);
                if (run.Revision != RevisionKind.None)
                    DrawRevisionMark(g, run, new RectangleF(x, y, w, fh));
            }
        }

        private static void DrawRevisionMark(Graphics g, DRun run, RectangleF r)
        {
            if (run.Revision == RevisionKind.Delete)
            {
                using (var pen = new Pen(Color.FromArgb(196, 58, 58), 1f))
                    g.DrawLine(pen, r.Left, r.Top + r.Height * 0.55f, r.Right, r.Top + r.Height * 0.55f);
            }
            else if (run.Revision == RevisionKind.Insert)
            {
                using (var pen = new Pen(Color.FromArgb(36, 92, 190), 1f))
                    g.DrawLine(pen, r.Left, r.Bottom - 1, r.Right, r.Bottom - 1);
            }
        }

        private void DrawScrollbar(Graphics g)
        {
            int maxScroll = MaxScroll;
            if (maxScroll <= 0) return;

            var track = new Rectangle(Width - 12, 8, 8, Height - 16);
            Theme.FillRound(g, track, 4, Color.FromArgb(214, 218, 224));

            float ratio = (float)Height / TotalContentHeight;
            int thumbH = Math.Max(30, (int)(track.Height * ratio));
            int travel = track.Height - thumbH;
            int thumbY = track.Y + (maxScroll == 0 ? 0 : (int)(travel * ((float)_scroll / maxScroll)));
            Theme.FillRound(g, new Rectangle(track.X, thumbY, 8, thumbH), 4, Color.FromArgb(120, 128, 138));
        }

        private void InvalidateCaret()
        {
            if (_lastCaretRect.Width > 0) Invalidate(_lastCaretRect);
            else Invalidate();
        }

        // ---------------- 坐标换算 ----------------

        private void ComputeCaretScreen()
        {
            EnsureLayout();
            if (_editTable != null && _editTableLine != null)
            {
                var cell = TableCellRect(_editTableLine, _editRow, _editCol);
                string s = _editTable.Get(_editRow, _editCol);
                int pos = Math.Max(0, Math.Min(s.Length, _editPos));
                var font = DocFonts.Get(Theme.UiFamily, 10.5f, _editRow == 0 ? FontStyle.Bold : FontStyle.Regular);
                float tw;
                using (var g = CreateGraphics())
                    tw = g.MeasureString(s.Substring(0, pos), font, 1000, StringFormat.GenericTypographic).Width;
                float tz = _zoom;
                float tpx = PageLeft;
                float tspan = PageSpan;
                _caretScreenX = (int)(tpx + (DocLayout.Margin + cell.X + DTable.CellPad + tw) * tz);
                _caretScreenY = (int)(PadTop - _scroll + _editTableLine.Page * tspan + (DocLayout.Margin + cell.Y + 7) * tz);
                _lastCaretRect = new Rectangle(_caretScreenX - 4, _caretScreenY - 4, 10, (int)((cell.Height - 14) * tz) + 8);
                return;
            }
            var line = _layout.FindLine(_caret, false);
            if (line == null) { _caretScreenX = 0; _caretScreenY = 0; return; }
            float z = _zoom;
            float span = PageSpan;
            float px = PageLeft;
            float relY = line.Y - line.Page * DocLayout.ContentH;
            _caretScreenX = (int)(px + (DocLayout.Margin + _layout.XAt(line, _caret)) * z);
            _caretScreenY = (int)(PadTop - _scroll + line.Page * span + (DocLayout.Margin + relY) * z + line.H * z);
            _lastCaretRect = new Rectangle(_caretScreenX - 4, _caretScreenY - (int)(line.H * z) - 4, 10, (int)(line.H * z) + 8);
        }

        private int OffsetAt(Point p)
        {
            EnsureLayout();
            float z = _zoom;
            float px = PageLeft;
            float span = PageSpan;
            float relY = p.Y + _scroll - PadTop;
            int page = (int)Math.Floor(relY / span);
            page = Math.Max(0, Math.Min(_layout.Pages - 1, page));
            float localY = (relY - page * span) / z - DocLayout.Margin;
            float localX = (p.X - px) / z - DocLayout.Margin;
            return _layout.HitTest(localX, page * DocLayout.ContentH + localY);
        }

        private void EnsureCaretVisible()
        {
            EnsureLayout();
            ComputeCaretScreen();
            int margin = 40;
            if (_caretScreenY < margin) _scroll -= (margin - _caretScreenY);
            else if (_caretScreenY > Height - 20) _scroll += (_caretScreenY - Height + 40);
            ClampScroll();
        }

        // ---------------- 编辑 ----------------

        private bool HasSelection { get { return _anchor != _caret; } }

        // ---------------- 表格 ----------------

        public bool IsEditingTable { get { return _editTable != null; } }
        public int PageCount { get { EnsureLayout(); return _layout.Pages; } }

        public string HeaderText { get { return _model.HeaderText; } }
        public string FooterText { get { return _model.FooterText; } }
        public bool PageNumbers { get { return _model.PageNumbers; } }
        public bool TrackChanges { get { return _trackChanges; } }
        public int RevisionCount { get { return _model.RevisionCount; } }
        public System.Collections.Generic.List<DocStyle> Styles { get { return _model.Styles; } }
        public System.Collections.Generic.List<DComment> Comments { get { return _model.Comments; } }
        public int SectionCount { get { return _model.Sections.Count; } }
        public int ActiveSection { get { return _model.SectionIndexAt(_model.PosAt(_caret).P); } }
        public DocSection ActiveSectionProps { get { return _model.Sections[ActiveSection]; } }
        public string ActiveStyleName
        {
            get
            {
                var p = _model.Paras[_model.PosAt(_caret).P];
                return string.IsNullOrEmpty(p.StyleName) ? "正文" : p.StyleName;
            }
        }

        public void SetTrackChanges(bool on)
        {
            _trackChanges = on;
            Invalidate();
        }

        public void ToggleTrackChanges()
        {
            SetTrackChanges(!_trackChanges);
        }

        public void AcceptAllRevisions()
        {
            if (_model.RevisionCount == 0) return;
            BeforeEdit(true);
            _model.AcceptAllRevisions();
            _model.Normalize();
            _caret = Math.Min(_caret, _model.Length);
            MarkEdited();
            Invalidate();
        }

        public void RejectAllRevisions()
        {
            if (_model.RevisionCount == 0) return;
            BeforeEdit(true);
            _model.RejectAllRevisions();
            _model.Normalize();
            _caret = Math.Min(_caret, _model.Length);
            MarkEdited();
            Invalidate();
        }

        public void InsertSectionBreak()
        {
            BeforeEdit(true);
            int at = _model.InsertSectionBreak(_caret);
            _caret = at;
            _anchor = at;
            MarkEdited();
            Invalidate();
        }

        public void SetSectionHeaderFooter(int index, string header, string footer, bool pageNumbers)
        {
            if (index < 0 || index >= _model.Sections.Count) return;
            BeforeEdit(true);
            _model.Sections[index].HeaderText = (header ?? "").Trim();
            _model.Sections[index].FooterText = (footer ?? "").Trim();
            _model.Sections[index].PageNumbers = pageNumbers;
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void SetSectionLandscape(int index, bool landscape)
        {
            if (index < 0 || index >= _model.Sections.Count) return;
            BeforeEdit(true);
            _model.Sections[index].Landscape = landscape;
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void ApplyParagraphStyle(string styleName)
        {
            var st = _model.StyleByName(styleName);
            if (st == null) return;
            BeforeEdit(true);
            int a = Math.Min(_anchor, _caret);
            int b = Math.Max(_anchor, _caret);
            int p1 = _model.PosAt(a).P;
            int p2 = _model.PosAt(b).P;
            for (int i = p1; i <= p2 && i < _model.Paras.Count; i++)
            {
                var p = _model.Paras[i];
                p.StyleName = st.Name;
                p.SpaceAfter = st.SpaceAfter;
                p.Align = st.Align;
                foreach (var r in p.Runs)
                {
                    r.Font = st.Font;
                    r.Size = st.Size;
                    r.Bold = st.Bold;
                    r.Italic = st.Italic;
                    r.Color = st.Color;
                }
            }
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void UpdateStyle(DocStyle style)
        {
            if (style == null) return;
            BeforeEdit(true);
            DocStyle target = null;
            foreach (var s in _model.Styles)
                if (string.Equals(s.Name, style.Name, StringComparison.OrdinalIgnoreCase)) { target = s; break; }
            if (target == null)
            {
                style.Id = "NOVA" + (_model.Styles.Count + 1);
                _model.Styles.Add(style.Clone());
            }
            else
            {
                target.Font = style.Font;
                target.Size = style.Size;
                target.Bold = style.Bold;
                target.Italic = style.Italic;
                target.Color = style.Color;
                target.SpaceAfter = style.SpaceAfter;
                target.Align = style.Align;
            }
            foreach (var p in _model.Paras)
            {
                if (!string.Equals(p.StyleName, style.Name, StringComparison.OrdinalIgnoreCase)) continue;
                p.SpaceAfter = style.SpaceAfter;
                p.Align = style.Align;
                foreach (var r in p.Runs)
                {
                    r.Font = style.Font; r.Size = style.Size; r.Bold = style.Bold;
                    r.Italic = style.Italic; r.Color = style.Color;
                }
            }
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void AddComment(string text)
        {
            text = (text ?? "").Trim();
            if (text.Length == 0) return;
            BeforeEdit(true);
            int a = Math.Min(_anchor, _caret);
            int b = Math.Max(_anchor, _caret);
            int p1 = _model.PosAt(a).P;
            int p2 = _model.PosAt(b).P;
            if (p1 > p2) { int t = p1; p1 = p2; p2 = t; }
            int id = 0;
            foreach (var c in _model.Comments) id = Math.Max(id, c.Id + 1);
            _model.Comments.Add(new DComment { Id = id, P1 = p1, P2 = p2, Text = text });
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void DeleteComment(DComment comment)
        {
            if (comment == null) return;
            BeforeEdit(true);
            _model.Comments.Remove(comment);
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void SetHeaderFooter(string header, string footer)
        {
            BeforeEdit(true);
            _model.HeaderText = (header ?? "").Trim();
            _model.FooterText = (footer ?? "").Trim();
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void SetPageNumbers(bool on)
        {
            if (_model.PageNumbers == on) return;
            BeforeEdit(true);
            _model.PageNumbers = on;
            _model.Version++;
            MarkEdited();
            Invalidate();
        }

        public void InsertTable(int rows, int cols)
        {
            BeforeEdit(true);
            var pos = _model.PosAt(_caret);
            int at = pos.P + 1;
            var tp = new DPara { Table = new DTable(rows, cols), SpaceAfter = 10f };
            var np = new DPara();
            np.Runs.Add(new DRun());
            _model.Paras.Insert(at, np);
            _model.Paras.Insert(at, tp);
            _model.Version++;
            _caret = _model.ParaStart(at + 1);
            _anchor = _caret;
            MarkEdited();
            EnsureLayout();
            StartTableEdit(tp.Table, 0, 0, 0);
        }

        public void InsertImage(byte[] data, int pixelW, int pixelH, string ext)
        {
            if (data == null || data.Length == 0) return;
            BeforeEdit(true);
            var pos = _model.PosAt(_caret);
            int at = pos.P + 1;
            var ip = new DPara { Image = new DImage { Data = data, PixelW = Math.Max(1, pixelW), PixelH = Math.Max(1, pixelH), Ext = ext ?? "png" }, SpaceAfter = 10f };
            var np = new DPara();
            np.Runs.Add(new DRun());
            _model.Paras.Insert(at, np);
            _model.Paras.Insert(at, ip);
            _model.Version++;
            _caret = _model.ParaStart(at + 1);
            _anchor = _caret;
            MarkEdited();
            EnsureLayout();
            Invalidate();
            EnsureCaretVisible();
        }

        public void TableInsertRow()
        {
            if (_editTable == null) return;
            BeforeEdit(true);
            _editTable.InsertRow(_editRow + 1);
            _editRow = Math.Min(_editTable.Rows - 1, _editRow + 1);
            _editPos = 0;
            _layoutDirty = true;
            MarkEdited();
        }

        public void TableDeleteRow()
        {
            if (_editTable == null || _editTable.Rows <= 1) return;
            BeforeEdit(true);
            int del = _editRow == 0 ? 1 : _editRow;
            _editTable.DeleteRow(del);
            _editRow = Math.Max(0, Math.Min(_editTable.Rows - 1, _editRow));
            _editPos = Math.Min(_editPos, _editTable.Get(_editRow, _editCol).Length);
            _layoutDirty = true;
            MarkEdited();
        }

        public void TableInsertCol()
        {
            if (_editTable == null) return;
            BeforeEdit(true);
            _editTable.InsertCol(_editCol + 1);
            _editCol = Math.Min(_editTable.Cols - 1, _editCol + 1);
            _editPos = 0;
            _layoutDirty = true;
            MarkEdited();
        }

        public void TableDeleteCol()
        {
            if (_editTable == null || _editTable.Cols <= 1) return;
            BeforeEdit(true);
            _editTable.DeleteCol(_editCol);
            _editCol = Math.Max(0, Math.Min(_editTable.Cols - 1, _editCol));
            _editPos = Math.Min(_editPos, _editTable.Get(_editRow, _editCol).Length);
            _layoutDirty = true;
            MarkEdited();
        }

        public void ExitTableEdit()
        {
            if (_editTable == null) return;
            _editTable = null;
            _editTableLine = null;
            _caretOn = true;
            Invalidate();
            RaiseState();
        }

        private void StartTableEdit(DTable table, int row, int col, int pos)
        {
            EnsureLayout();
            DLine line = FindTableLine(table);
            if (line == null) return;
            _editTable = table;
            _editTableLine = line;
            _editRow = Math.Max(0, Math.Min(table.Rows - 1, row));
            _editCol = Math.Max(0, Math.Min(table.Cols - 1, col));
            _editPos = Math.Max(0, Math.Min(table.Get(_editRow, _editCol).Length, pos));
            _dragSelect = false;
            _caretOn = true;
            _anchor = _caret = _model.ParaStart(line.P);
            ComputeCaretScreen();
            Invalidate();
            RaiseState();
        }

        private DLine FindTableLine(DTable table)
        {
            foreach (var l in _layout.Lines) if (l.Table == table) return l;
            return null;
        }

        private RectangleF TableCellRect(DLine line, int row, int col)
        {
            float top = line.Y - line.Page * DocLayout.ContentH;
            float x = DocLayout.ContentW * col / _editTable.Cols;
            float w = DocLayout.ContentW / _editTable.Cols;
            return new RectangleF(x, top + _editTable.RowTop(row), w, _editTable.RowHeight(row));
        }

        private bool TableHit(Point p, out DTable table, out DLine line, out int row, out int col, out float localX)
        {
            table = null; line = null; row = 0; col = 0; localX = 0;
            EnsureLayout();
            float z = _zoom;
            float px = PageLeft;
            float span = PageSpan;
            float relY = p.Y + _scroll - PadTop;
            int page = (int)Math.Floor(relY / span);
            page = Math.Max(0, Math.Min(_layout.Pages - 1, page));
            float localY = (relY - page * span) / z - DocLayout.Margin;
            float lx = (p.X - px) / z - DocLayout.Margin;
            if (lx < 0 || lx > DocLayout.ContentW) return false;
            float docY = page * DocLayout.ContentH + localY;

            foreach (var l in _layout.Lines)
            {
                if (l.Table == null || docY < l.Y || docY > l.Y + l.H) continue;
                table = l.Table; line = l;
                float ty = docY - l.Y;
                int r = 0;
                float acc = 0;
                for (int i = 0; i < table.Rows; i++)
                {
                    float h = table.RowHeight(i);
                    if (ty <= acc + h) { r = i; break; }
                    acc += h;
                }
                row = r;
                col = Math.Max(0, Math.Min(table.Cols - 1, (int)Math.Floor(lx / (DocLayout.ContentW / table.Cols))));
                localX = lx - DocLayout.ContentW * col / table.Cols;
                return true;
            }
            return false;
        }

        private int TablePosFromX(DTable table, int row, int col, float localX)
        {
            string text = table.Get(row, col);
            var font = DocFonts.Get(Theme.UiFamily, 10.5f, row == 0 ? FontStyle.Bold : FontStyle.Regular);
            int best = 0;
            float bestD = float.MaxValue;
            using (var g = CreateGraphics())
            {
                for (int i = 0; i <= text.Length; i++)
                {
                    float w = g.MeasureString(text.Substring(0, i), font, 1000, StringFormat.GenericTypographic).Width;
                    float d = Math.Abs(w - (localX - DTable.CellPad));
                    if (d < bestD) { bestD = d; best = i; }
                }
            }
            return best;
        }

        private void SetTableCell(DTable table, int row, int col, string text)
        {
            BeforeEdit(false);
            table.Set(row, col, text);
            _layoutDirty = true;
            MarkEdited();
        }

        private void MoveTableCell(int dr, int dc)
        {
            if (_editTable == null) return;
            int nr = _editRow + dr;
            int nc = _editCol + dc;
            if (nr < 0) nr = 0;
            if (nr >= _editTable.Rows) nr = _editTable.Rows - 1;
            if (nc < 0) nc = 0;
            if (nc >= _editTable.Cols) nc = _editTable.Cols - 1;
            _editRow = nr;
            _editCol = nc;
            _editPos = _editTable.Get(nr, nc).Length;
            _caretOn = true;
            Invalidate();
            RaiseState();
        }


        private void SelRange(out int a, out int b)
        {
            a = Math.Min(_anchor, _caret);
            b = Math.Max(_anchor, _caret);
        }

        private void BeforeEdit(bool force)
        {
            int now = Environment.TickCount;
            if (force || Math.Abs(now - _lastEditTick) > 900)
            {
                try { _undo.Record(DocxIO.ToBytes(_model)); } catch { }
            }
            _lastEditTick = now;
        }

        private void MarkEdited()
        {
            _dirty = true;
            _layoutDirty = true;
            RaiseState();
            Invalidate();
        }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }

        private void InsertText(string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            if (_editTable != null) { InsertTableChar(text); return; }

            var at = _model.PosAt(_caret);
            if (at.P < _model.Paras.Count && _model.Paras[at.P].Table != null)
            {
                BeforeEdit(true);
                var np = new DPara();
                np.Runs.Add(new DRun());
                _model.Paras.Insert(at.P + 1, np);
                _model.Version++;
                _caret = _model.ParaStart(at.P + 1);
                _anchor = _caret;
                _layoutDirty = true;
            }

            BeforeEdit(false);
            if (HasSelection)
            {
                int a, b;
                SelRange(out a, out b);
                if (_trackChanges) _model.MarkRange(a, b, RevisionKind.Delete);
                else _model.DeleteRange(a, b);
                _caret = a;
            }
            var proto = _pending.Clone();
            proto.Text = "";
            if (_trackChanges) proto.Revision = RevisionKind.Insert;
            _caret = _model.InsertText(_caret, text, proto);
            _anchor = _caret;
            _caretOn = true;
            MarkEdited();
            EnsureCaretVisible();
        }

        private void DeleteBack()
        {
            if (HasSelection)
            {
                BeforeEdit(true);
                int a, b;
                SelRange(out a, out b);
                if (_trackChanges) _model.MarkRange(a, b, RevisionKind.Delete);
                else _model.DeleteRange(a, b);
                _caret = a;
                _anchor = a;
                MarkEdited();
                EnsureCaretVisible();
                return;
            }
            if (_caret <= 0) return;
            BeforeEdit(false);
            int target = _caret - 1;
            if (target > 0 && _caret - 2 >= 0)
            {
                // 以词删除更符合中文输入习惯：仅 Ctrl+Backspace 使用
            }
            if (_trackChanges) _model.MarkRange(target, _caret, RevisionKind.Delete);
            else _model.DeleteRange(target, _caret);
            _caret = target;
            _anchor = target;
            _pending = _model.StyleAt(_caret);
            MarkEdited();
            EnsureCaretVisible();
        }

        private void DeleteForward()
        {
            if (HasSelection)
            {
                DeleteBack();
                return;
            }
            if (_caret >= _model.Length) return;
            BeforeEdit(false);
            if (_trackChanges)
            {
                _model.MarkRange(_caret, _caret + 1, RevisionKind.Delete);
                int n = _caret + 1;
                while (n < _model.Length && _model.StyleAt(n).Revision == RevisionKind.Delete) n++;
                _caret = n;
                _anchor = n;
            }
            else
            {
                _model.DeleteRange(_caret, _caret + 1);
            }
            _pending = _model.StyleAt(Math.Min(_caret, _model.Length));
            MarkEdited();
            EnsureCaretVisible();
        }

        private void SelectAll()
        {
            _anchor = 0;
            _caret = _model.Length;
            Invalidate();
            RaiseState();
        }

        private void CopySelection(bool cut)
        {
            if (!HasSelection) return;
            int a, b;
            SelRange(out a, out b);
            string text = _model.TextInRange(a, b);
            try { Clipboard.SetText(text); } catch { }
            if (cut)
            {
                BeforeEdit(true);
                _model.DeleteRange(a, b);
                _caret = a;
                _anchor = a;
                MarkEdited();
            }
        }

        private void Paste()
        {
            string text = null;
            try
            {
                if (Clipboard.ContainsText()) text = Clipboard.GetText();
            }
            catch { }
            if (string.IsNullOrEmpty(text)) return;
            if (TryPasteTable(text)) return;
            InsertText(text);
        }

        /// <summary>识别 Excel/PPT 复制来的 Tab 分隔文本，粘贴为 Word 原生表格。</summary>
        private bool TryPasteTable(string text)
        {
            if (text.IndexOf('\t') < 0) return false;
            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            int rows = lines.Length;
            while (rows > 0 && lines[rows - 1].Length == 0) rows--;
            if (rows < 1) return false;
            var cells = new List<string[]>(rows);
            int cols = 0;
            for (int i = 0; i < rows; i++)
            {
                var parts = lines[i].Split('\t');
                if (parts.Length < 2) return false;
                cols = Math.Max(cols, parts.Length);
                cells.Add(parts);
            }
            if (cols < 2) return false;

            BeforeEdit(true);
            if (HasSelection)
            {
                int a, b;
                SelRange(out a, out b);
                _model.DeleteRange(a, b);
                _caret = a;
                _anchor = a;
            }
            var pos = _model.PosAt(_caret);
            int at = Math.Max(0, Math.Min(_model.Paras.Count, pos.P + 1));
            var dt = new DTable(rows, cols);
            for (int r = 0; r < rows; r++)
                for (int c = 0; c < cols; c++)
                    if (c < cells[r].Length) dt.Set(r, c, cells[r][c]);
            var tp = new DPara { Table = dt, SpaceAfter = 10f };
            var np = new DPara();
            np.Runs.Add(new DRun());
            _model.Paras.Insert(at, np);
            _model.Paras.Insert(at, tp);
            _model.Version++;
            _caret = _model.ParaStart(at + 1);
            _anchor = _caret;
            _layoutDirty = true;
            MarkEdited();
            EnsureLayout();
            RaiseState();
            Invalidate();
            return true;
        }

        private void MoveCaret(int offset, bool extend)
        {
            offset = Math.Max(0, Math.Min(_model.Length, offset));
            if (!extend) _anchor = offset;
            _caret = offset;
            _caretOn = true;
            _pending = _model.StyleAt(_caret);
            EnsureCaretVisible();
            Invalidate();
            RaiseState();
        }

        private void MoveLine(int direction, bool extend)
        {
            EnsureLayout();
            var line = _layout.FindLine(_caret, false);
            if (line == null) return;
            int index = _layout.Lines.IndexOf(line);
            int target = index + direction;
            if (target < 0 || target >= _layout.Lines.Count)
            {
                MoveCaret(direction < 0 ? 0 : _model.Length, extend);
                return;
            }
            var tl = _layout.Lines[target];
            float x = _layout.XAt(line, _caret);
            int offset = _layout.HitTest(x, tl.Y + tl.H / 2);
            MoveCaret(offset, extend);
        }

        private int LineStart()
        {
            var line = _layout.FindLine(_caret, false);
            return line == null ? 0 : _layout.ParaGlobalStart(line);
        }

        private int LineEnd()
        {
            var line = _layout.FindLine(_caret, false);
            return line == null ? _model.Length : _layout.ParaGlobalEnd(line);
        }

        // ---------------- 格式 ----------------

        public void ToggleBold()
        {
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                bool cur = _model.StyleAt(a).Bold;
                _model.ApplyStyle(a, b, r => r.Bold = !cur);
                MarkEdited();
                _pending = _model.StyleAt(_caret);
            }
            else
            {
                _pending.Bold = !_pending.Bold;
            }
        }

        public void ToggleItalic()
        {
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                bool cur = _model.StyleAt(a).Italic;
                _model.ApplyStyle(a, b, r => r.Italic = !cur);
                MarkEdited();
                _pending = _model.StyleAt(_caret);
            }
            else _pending.Italic = !_pending.Italic;
        }

        public void ToggleUnderline()
        {
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                bool cur = _model.StyleAt(a).Underline;
                _model.ApplyStyle(a, b, r => r.Underline = !cur);
                MarkEdited();
                _pending = _model.StyleAt(_caret);
            }
            else _pending.Underline = !_pending.Underline;
        }

        public void ShiftFontSize(float delta)
        {
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                _model.ApplyStyle(a, b, r =>
                {
                    r.Size = Math.Max(6, Math.Min(72, r.Size + delta));
                });
                MarkEdited();
                _pending = _model.StyleAt(_caret);
            }
            else
            {
                _pending.Size = Math.Max(6, Math.Min(72, _pending.Size + delta));
            }
        }

        public void SetAlign(HAlign align)
        {
            int a, b;
            SelRange(out a, out b);
            _model.ApplyParagraph(a, b, p => p.Align = align);
            MarkEdited();
        }

        public void ToggleBullet()
        {
            int a, b;
            SelRange(out a, out b);
            bool target = !_model.Paras[_model.PosAt(a).P].Bullet;
            _model.ApplyParagraph(a, b, p => p.Bullet = target);
            MarkEdited();
        }

        private static readonly Color[] InkPalette =
        {
            Color.FromArgb(24,26,30), Color.FromArgb(196,64,64), Color.FromArgb(46,110,214),
            Color.FromArgb(0,140,104), Color.FromArgb(150,96,32), Color.White
        };

        private int _colorIndex = 0;

        public void CycleColor()
        {
            _colorIndex = (_colorIndex + 1) % InkPalette.Length;
            var c = InkPalette[_colorIndex];
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                _model.ApplyStyle(a, b, r => r.Color = c);
                MarkEdited();
            }
            _pending.Color = c;
        }

        public void InsertPageBreak()
        {
            BeforeEdit(false);
            _caret = _model.InsertPageBreak(_caret);
            _anchor = _caret;
            _pending = _model.StyleAt(_caret);
            _layoutDirty = true;
            MarkEdited();
            EnsureCaretVisible();
            RaiseState();
        }

        public void SetHighlight(Color c)
        {
            ApplyChar(r => r.Highlight = c);
            MarkEdited();
        }

        public void ClearHighlight()
        {
            ApplyChar(r => r.Highlight = Color.Transparent);
            MarkEdited();
        }

        public int PageBreakCount { get { return _model.PageBreakCount; } }

        /// <summary>在文档开头生成/更新自动目录：扫描标题 1/2/3，页码来自当前排版。</summary>
        public int GenerateTableOfContents()
        {
            BeforeEdit(true);
            int oldCaret = _caret;
            int oldLength = _model.Length;

            for (int i = _model.Paras.Count - 1; i >= 0; i--)
            {
                string sn = _model.Paras[i].StyleName ?? "";
                if (sn == "目录标题" || sn.StartsWith("目录 ")) _model.Paras.RemoveAt(i);
            }

            var heads = new List<DPara>();
            var levels = new List<int>();
            foreach (var p in _model.Paras)
            {
                if (p.Table != null || p.Image != null) continue;
                string text = p.Text.Trim();
                if (text.Length == 0) continue;
                int level = 0;
                if (p.StyleName == "标题 1") level = 1;
                else if (p.StyleName == "标题 2") level = 2;
                else if (p.StyleName == "标题 3") level = 3;
                if (level == 0) continue;
                heads.Add(p);
                levels.Add(level);
            }

            if (heads.Count == 0)
            {
                _layoutDirty = true;
                MarkEdited();
                EnsureLayout();
                Invalidate();
                RaiseState();
                return 0;
            }

            var title = new DPara { StyleName = "目录标题", SpaceAfter = 12f };
            title.Runs.Add(new DRun { Text = "目录", Size = 18f, Bold = true, Color = Color.FromArgb(24, 26, 30) });
            _model.Paras.Insert(0, title);

            var entries = new List<DPara>();
            for (int i = 0; i < heads.Count; i++)
            {
                int level = levels[i];
                var e = new DPara { StyleName = "目录 " + level, SpaceAfter = 6f - level };
                var r = new DRun
                {
                    Text = TocPrefix(level) + heads[i].Text.Trim() + "  ……  1",
                    Size = level == 1 ? 11f : (level == 2 ? 10.5f : 10f),
                    Color = level == 1 ? Color.FromArgb(40, 44, 52) : Color.FromArgb(96, 102, 112)
                };
                e.Runs.Add(r);
                entries.Add(e);
                _model.Paras.Insert(1 + i, e);
            }

            _layoutDirty = true;
            EnsureLayout();
            int shift = 1 + heads.Count;
            for (int i = 0; i < heads.Count; i++)
            {
                int idx = _model.Paras.IndexOf(heads[i]);
                if (idx < 0) idx = i + shift;
                int off = _model.ParaStart(idx);
                var line = _layout.FindLine(off, true);
                int page = line == null ? 1 : line.Page + 1;
                var r = entries[i].Runs[0];
                string t = TocPrefix(levels[i]) + heads[i].Text.Trim() + "  ……  " + page;
                if (r.Text != t) r.Text = t;
            }

            _layoutDirty = true;
            EnsureLayout();
            int delta = _model.Length - oldLength;
            _caret = Math.Max(0, Math.Min(_model.Length, oldCaret + delta));
            _anchor = _caret;
            MarkEdited();
            EnsureCaretVisible();
            RaiseState();
            Invalidate();
            return heads.Count;
        }

        private static string TocPrefix(int level)
        {
            if (level <= 1) return "";
            if (level == 2) return "    ";
            return "        ";
        }

        public int TocEntryCount
        {
            get
            {
                int n = 0;
                foreach (var p in _model.Paras)
                    if ((p.StyleName ?? "").StartsWith("目录 ") && p.Text.Trim().Length > 0) n++;
                return n;
            }
        }


        // ---------------- Office 常用能力 ----------------

        private DRun CurrentProto()
        {
            int a, b;
            SelRange(out a, out b);
            return b > a ? _model.StyleAt(a) : _pending.Clone();
        }

        public bool CurrentBold { get { return CurrentProto().Bold; } }
        public bool CurrentItalic { get { return CurrentProto().Italic; } }
        public bool CurrentUnderline { get { return CurrentProto().Underline; } }
        public bool CurrentStrike { get { return CurrentProto().Strike; } }
        public string CurrentFont { get { return CurrentProto().Font; } }
        public float CurrentFontSize { get { return CurrentProto().Size; } }
        public Color CurrentTextColor { get { return CurrentProto().Color; } }
        public int SelectionStart { get { int a, b; SelRange(out a, out b); return a; } }
        public int SelectionLength { get { int a, b; SelRange(out a, out b); return b - a; } }
        public bool HasTextSelection { get { int a, b; SelRange(out a, out b); return b > a; } }

        private void ApplyChar(Action<DRun> apply)
        {
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                _model.ApplyStyle(a, b, apply);
                MarkEdited();
                _pending = _model.StyleAt(_caret);
            }
            else
            {
                apply(_pending);
                RaiseState();
            }
        }

        public void ToggleStrike()
        {
            int a, b;
            SelRange(out a, out b);
            if (b > a)
            {
                bool cur = _model.StyleAt(a).Strike;
                _model.ApplyStyle(a, b, r => r.Strike = !cur);
                MarkEdited();
                _pending = _model.StyleAt(_caret);
            }
            else _pending.Strike = !_pending.Strike;
            RaiseState();
        }

        public void SetFontFamily(string family)
        {
            if (string.IsNullOrWhiteSpace(family)) return;
            ApplyChar(r => r.Font = family);
        }

        public void SetFontSize(float size)
        {
            size = Math.Max(6f, Math.Min(96f, size));
            ApplyChar(r => r.Size = size);
        }

        public void SetTextColor(Color color)
        {
            ApplyChar(r => r.Color = color);
        }

        public void ApplyFontStyle(bool bold, bool italic, bool underline, bool strike)
        {
            ApplyChar(r =>
            {
                r.Bold = bold;
                r.Italic = italic;
                r.Underline = underline;
                r.Strike = strike;
            });
        }

        public void SelectRange(int start, int length)
        {
            int total = _model.Length;
            start = Math.Max(0, Math.Min(total, start));
            length = Math.Max(0, Math.Min(total - start, length));
            _anchor = start;
            _caret = start + length;
            _pending = _model.StyleAt(_caret);
            _caretOn = true;
            EnsureLayout();
            EnsureCaretVisible();
            Invalidate();
            RaiseState();
        }

        public void Copy() { CopySelection(false); }
        public void Cut() { CopySelection(true); }
        public void PasteFromClipboard() { Paste(); }
        public void SelectAllContent() { SelectAll(); }

        public bool FindNext(string text, bool matchCase)
        {
            if (string.IsNullOrEmpty(text)) return false;
            string all = FullText();
            int from = HasTextSelection ? Math.Max(_caret, _anchor) : _caret;
            int idx = all.IndexOf(text, Math.Min(from, all.Length),
                matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);
            if (idx < 0 && from > 0)
                idx = all.IndexOf(text, 0, matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return false;
            SelectRange(idx, text.Length);
            return true;
        }

        public bool ReplaceCurrent(string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(find)) return false;
            string selected = SelectionLength > 0 ? _model.TextInRange(SelectionStart, SelectionStart + SelectionLength) : "";
            bool match = matchCase
                ? string.Equals(selected, find, StringComparison.Ordinal)
                : string.Equals(selected, find, StringComparison.OrdinalIgnoreCase);
            if (!match)
            {
                if (!FindNext(find, matchCase)) return false;
                selected = _model.TextInRange(SelectionStart, SelectionStart + SelectionLength);
                match = matchCase
                    ? string.Equals(selected, find, StringComparison.Ordinal)
                    : string.Equals(selected, find, StringComparison.OrdinalIgnoreCase);
                if (!match) return false;
            }
            return ReplaceSelection(replacement);
        }

        public bool ReplaceSelection(string replacement)
        {
            int a = SelectionStart;
            int b = a + SelectionLength;
            if (b <= a) return false;
            BeforeEdit(true);
            var proto = _model.StyleAt(a);
            proto.Text = "";
            _model.DeleteRange(a, b);
            int end = a;
            if (!string.IsNullOrEmpty(replacement))
                end = _model.InsertText(a, replacement, proto);
            _caret = end;
            _anchor = end;
            _pending = _model.StyleAt(end);
            MarkEdited();
            EnsureCaretVisible();
            return true;
        }

        public int ReplaceAll(string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(find)) return 0;
            int count = 0;
            int guard = 0;
            string all = FullText();
            int from = 0;
            var cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            while (guard++ < 10000)
            {
                int idx = all.IndexOf(find, from, cmp);
                if (idx < 0) break;
                BeforeEdit(true);
                var proto = _model.StyleAt(idx);
                proto.Text = "";
                _model.DeleteRange(idx, idx + find.Length);
                if (!string.IsNullOrEmpty(replacement))
                    _model.InsertText(idx, replacement, proto);
                count++;
                all = FullText();
                from = idx + (replacement == null ? 0 : replacement.Length);
                if (from > all.Length) break;
            }
            if (count > 0)
            {
                _caret = Math.Min(_caret, _model.Length);
                _anchor = Math.Min(_anchor, _model.Length);
                _pending = _model.StyleAt(_caret);
                MarkEdited();
            }
            return count;
        }

        private string FullText()
        {
            var sb = new System.Text.StringBuilder();
            for (int i = 0; i < _model.Paras.Count; i++)
            {
                if (i > 0) sb.Append('\n');
                sb.Append(_model.Paras[i].Text);
            }
            return sb.ToString();
        }

        // ---------------- 输入 ----------------

        protected override bool IsInputKey(Keys keyData)
        {
            Keys k = keyData & Keys.KeyCode;
            if (k == Keys.Left || k == Keys.Right || k == Keys.Up || k == Keys.Down ||
                k == Keys.Home || k == Keys.End || k == Keys.PageUp || k == Keys.PageDown ||
                k == Keys.Delete || k == Keys.Back) return true;
            return base.IsInputKey(keyData);
        }

        private bool HandleTableKey(KeyEventArgs e)
        {
            bool shift = e.Shift;
            switch (e.KeyCode)
            {
                case Keys.Escape:
                    ExitTableEdit(); e.SuppressKeyPress = true; return true;
                case Keys.Tab:
                    MoveTableCell(0, shift ? -1 : 1); e.SuppressKeyPress = true; return true;
                case Keys.Enter:
                    MoveTableCell(1, 0); e.SuppressKeyPress = true; return true;
                case Keys.Left:
                    if (_editPos > 0) { _editPos--; _caretOn = true; Invalidate(); }
                    else MoveTableCell(0, -1);
                    e.SuppressKeyPress = true; return true;
                case Keys.Right:
                    if (_editPos < _editTable.Get(_editRow, _editCol).Length) { _editPos++; _caretOn = true; Invalidate(); }
                    else MoveTableCell(0, 1);
                    e.SuppressKeyPress = true; return true;
                case Keys.Up:
                    MoveTableCell(-1, 0); e.SuppressKeyPress = true; return true;
                case Keys.Down:
                    MoveTableCell(1, 0); e.SuppressKeyPress = true; return true;
                case Keys.Home:
                    _editPos = 0; _caretOn = true; Invalidate(); e.SuppressKeyPress = true; return true;
                case Keys.End:
                    _editPos = _editTable.Get(_editRow, _editCol).Length; _caretOn = true; Invalidate(); e.SuppressKeyPress = true; return true;
                case Keys.Back:
                    DeleteTableChar(true); e.SuppressKeyPress = true; return true;
                case Keys.Delete:
                    DeleteTableChar(false); e.SuppressKeyPress = true; return true;
                case Keys.Space:
                    InsertTableChar(" "); e.SuppressKeyPress = true; return true;
            }
            if (e.Control && (e.KeyCode == Keys.C || e.KeyCode == Keys.V || e.KeyCode == Keys.X ||
                              e.KeyCode == Keys.Z || e.KeyCode == Keys.Y))
            {
                e.SuppressKeyPress = true;
                return true;
            }
            return false;
        }

        private void InsertTableChar(string text)
        {
            if (_editTable == null || string.IsNullOrEmpty(text)) return;
            BeforeEdit(false);
            string s = _editTable.Get(_editRow, _editCol);
            int pos = Math.Max(0, Math.Min(s.Length, _editPos));
            _editTable.Set(_editRow, _editCol, s.Insert(pos, text));
            _editPos = pos + text.Length;
            _caretOn = true;
            _layoutDirty = true;
            MarkEdited();
        }

        private void DeleteTableChar(bool back)
        {
            if (_editTable == null) return;
            string s = _editTable.Get(_editRow, _editCol);
            int pos = Math.Max(0, Math.Min(s.Length, _editPos));
            if (back)
            {
                if (pos <= 0) return;
                BeforeEdit(false);
                _editTable.Set(_editRow, _editCol, s.Remove(pos - 1, 1));
                _editPos = pos - 1;
            }
            else
            {
                if (pos >= s.Length) return;
                BeforeEdit(false);
                _editTable.Set(_editRow, _editCol, s.Remove(pos, 1));
                _editPos = pos;
            }
            _caretOn = true;
            _layoutDirty = true;
            MarkEdited();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (_editTable != null && HandleTableKey(e)) return;
            bool ctrl = e.Control, shift = e.Shift;
            _caretOn = true;

            if (ctrl)
            {
                switch (e.KeyCode)
                {
                    case Keys.A: SelectAll(); e.SuppressKeyPress = true; return;
                    case Keys.B: ToggleBold(); e.SuppressKeyPress = true; return;
                    case Keys.I: ToggleItalic(); e.SuppressKeyPress = true; return;
                    case Keys.U: ToggleUnderline(); e.SuppressKeyPress = true; return;
                    case Keys.C: CopySelection(false); e.SuppressKeyPress = true; return;
                    case Keys.X: CopySelection(true); e.SuppressKeyPress = true; return;
                    case Keys.V: Paste(); e.SuppressKeyPress = true; return;
                    case Keys.Z: Undo(); e.SuppressKeyPress = true; return;
                    case Keys.Y: Redo(); e.SuppressKeyPress = true; return;
                    case Keys.Home: MoveCaret(0, shift); e.SuppressKeyPress = true; return;
                    case Keys.End: MoveCaret(_model.Length, shift); e.SuppressKeyPress = true; return;
                    case Keys.Left:
                        MoveCaret(_caret <= 0 ? 0 : _model.WordStart(_caret), shift); e.SuppressKeyPress = true; return;
                    case Keys.Right:
                        MoveCaret(_model.WordEnd(_caret), shift); e.SuppressKeyPress = true; return;
                }
            }

            switch (e.KeyCode)
            {
                case Keys.Left:
                    if (!shift && HasSelection) { int a, b; SelRange(out a, out b); MoveCaret(a, false); }
                    else MoveCaret(_caret - 1, shift);
                    e.SuppressKeyPress = true; break;
                case Keys.Right:
                    if (!shift && HasSelection) { int a, b; SelRange(out a, out b); MoveCaret(b, false); }
                    else MoveCaret(_caret + 1, shift);
                    e.SuppressKeyPress = true; break;
                case Keys.Up: MoveLine(-1, shift); e.SuppressKeyPress = true; break;
                case Keys.Down: MoveLine(1, shift); e.SuppressKeyPress = true; break;
                case Keys.Home: MoveCaret(LineStart(), shift); e.SuppressKeyPress = true; break;
                case Keys.End: MoveCaret(LineEnd(), shift); e.SuppressKeyPress = true; break;
                case Keys.PageUp:
                    _scroll -= Height - 60; ClampScroll(); Invalidate(); e.SuppressKeyPress = true; break;
                case Keys.PageDown:
                    _scroll += Height - 60; ClampScroll(); Invalidate(); e.SuppressKeyPress = true; break;
                case Keys.Back: DeleteBack(); e.SuppressKeyPress = true; break;
                case Keys.Delete: DeleteForward(); e.SuppressKeyPress = true; break;
                case Keys.Enter: InsertText("\n"); e.SuppressKeyPress = true; break;
                case Keys.Tab: InsertText("    "); e.SuppressKeyPress = true; break;
                case Keys.Space: InsertText(" "); e.SuppressKeyPress = true; break;
            }
        }

        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);
            if (_editTable != null)
            {
                if (e.KeyChar >= ' ' && e.KeyChar != 127) InsertTableChar(e.KeyChar.ToString());
                e.Handled = true;
                return;
            }
            if (e.KeyChar >= ' ' && e.KeyChar != 127)
            {
                InsertText(e.KeyChar.ToString());
                e.Handled = true;
            }
        }

        // ---------------- 鼠标 ----------------

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            if (e.Button != MouseButtons.Left) return;

            if (e.X >= Width - 14 && MaxScroll > 0)
            {
                _dragScroll = true;
                ScrollToThumb(e.Y);
                return;
            }

            DTable hitTable;
            DLine hitLine;
            int hitRow, hitCol;
            float hitX;
            if (TableHit(e.Location, out hitTable, out hitLine, out hitRow, out hitCol, out hitX))
            {
                StartTableEdit(hitTable, hitRow, hitCol, TablePosFromX(hitTable, hitRow, hitCol, hitX));
                return;
            }
            if (_editTable != null) ExitTableEdit();

            int off = OffsetAt(e.Location);
            if (e.Clicks == 2)
            {
                _anchor = _model.WordStart(off);
                _caret = _model.WordEnd(off);
            }
            else if (e.Clicks == 3)
            {
                var pos = _model.PosAt(off);
                int ps = _model.ParaStart(pos.P);
                _anchor = ps;
                _caret = ps + _model.Paras[pos.P].Text.Length;
            }
            else
            {
                _caret = off;
                _anchor = off;
                _dragSelect = true;
            }
            _pending = _model.StyleAt(_caret);
            _caretOn = true;
            Invalidate();
            RaiseState();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragScroll)
            {
                ScrollToThumb(e.Y);
                return;
            }
            if (_dragSelect && (e.Button & MouseButtons.Left) == MouseButtons.Left)
            {
                _caret = OffsetAt(e.Location);
                _caretOn = true;
                Invalidate();
                RaiseState();
            }
            Cursor = e.X >= Width - 14 && MaxScroll > 0 ? Cursors.Hand : Cursors.IBeam;
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _dragSelect = false;
            _dragScroll = false;
        }

        private void ScrollToThumb(int mouseY)
        {
            var track = new Rectangle(Width - 12, 8, 8, Height - 16);
            int maxScroll = MaxScroll;
            if (maxScroll <= 0) return;
            float ratio = (float)Height / TotalContentHeight;
            int thumbH = Math.Max(30, (int)(track.Height * ratio));
            int travel = Math.Max(1, track.Height - thumbH);
            float f = (float)(mouseY - track.Y - thumbH / 2) / travel;
            _scroll = (int)(maxScroll * Math.Max(0, Math.Min(1, f)));
            Invalidate();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if ((ModifierKeys & Keys.Control) == Keys.Control)
            {
                SetZoom(_zoom + (e.Delta > 0 ? 0.08f : -0.08f));
                return;
            }
            _scroll -= e.Delta;
            ClampScroll();
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            ClampScroll();
        }

        protected override void OnGotFocus(EventArgs e)
        {
            base.OnGotFocus(e);
            _caretOn = true;
            Invalidate();
        }

        protected override void OnLostFocus(EventArgs e)
        {
            base.OnLostFocus(e);
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            Cursor = Cursors.Default;
        }

        // ---------------- IME ----------------

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left; public int Top; public int Right; public int Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        private struct COMPOSITIONFORM
        {
            public int dwStyle;
            public POINT ptCurrentPos;
            public RECT rcArea;
        }

        [DllImport("imm32.dll")]
        private static extern IntPtr ImmGetContext(IntPtr hWnd);
        [DllImport("imm32.dll")]
        private static extern bool ImmReleaseContext(IntPtr hWnd, IntPtr hImc);
        [DllImport("imm32.dll")]
        private static extern bool ImmSetCompositionWindow(IntPtr hImc, ref COMPOSITIONFORM form);

        private const int WM_IME_STARTCOMPOSITION = 0x010D;
        private const int CFS_POINT = 0x0002;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_IME_STARTCOMPOSITION && Focused)
            {
                try
                {
                    ComputeCaretScreen();
                    var pt = PointToScreen(new Point(_caretScreenX, _caretScreenY));
                    IntPtr h = ImmGetContext(Handle);
                    if (h != IntPtr.Zero)
                    {
                        var form = new COMPOSITIONFORM
                        {
                            dwStyle = CFS_POINT,
                            ptCurrentPos = new POINT { X = pt.X, Y = pt.Y }
                        };
                        ImmSetCompositionWindow(h, ref form);
                        ImmReleaseContext(Handle, h);
                    }
                }
                catch { }
            }
            base.WndProc(ref m);
        }
    }
}

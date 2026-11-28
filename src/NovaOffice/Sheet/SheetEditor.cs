using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.Text;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;

namespace NovaOffice.Sheet
{
    /// <summary>电子表格编辑器：自绘网格、行列头、选框、滚动条与单元格编辑。</summary>
    public class SheetEditor : Control, IEditor
    {
        private Workbook _wb = Workbook.CreateBlank();
        private CalcEngine _calc;
        private int _activeRow, _activeCol;
        private int _anchorRow, _anchorCol;
        private int _scrollX, _scrollY;
        private bool _dragSel;
        private bool _dragV, _dragH;
        private const int FormulaH = 34;
        private const int HeaderH = 26;
        private const int HeaderW = 52;
        private const int TabH = 32;
        private const int BaseRowH = 26;
        private const int DefaultColW = 96;
        private float _sheetZoom = 1f;
        private int RowH { get { return Math.Max(14, (int)Math.Round(BaseRowH * _sheetZoom)); } }

        private int RowHAt(int r)
        {
            return _wb.Current.IsRowHidden(r) ? 0 : RowH;
        }

        private int RowY(int r)
        {
            int y = 0;
            for (int i = 0; i < r; i++) if (!_wb.Current.IsRowHidden(i)) y += RowH;
            return y;
        }

        private int RowAtY(int y)
        {
            int acc = 0;
            for (int r = 0; r < _maxRows; r++)
            {
                if (_wb.Current.IsRowHidden(r)) continue;
                if (y < acc + RowH) return r;
                acc += RowH;
            }
            return _maxRows - 1;
        }
        private readonly Dictionary<int, int> _colWidths = new Dictionary<int, int>();
        private int _dirty;
        private TextBox _edit;
        private bool _editing;
        private bool _commitGuard;
        private int _editRow, _editCol;
        private readonly List<byte[]> _undo = new List<byte[]>();
        private readonly List<byte[]> _redo = new List<byte[]>();
        private int _lastEditTick;
        private int[] _colLeft = new int[] { 0 };
        private int _maxRows = 220;
        private int _maxCols = 28;
        private SheetChart _activeChart;
        private bool _chartMove, _chartResize, _chartChanged;
        private Point _chartDown;
        private Rectangle _chartOrigRect;
        private int _chartOrigW, _chartOrigH;
        private SheetPivot _activePivot;
        private bool _pivotMove, _pivotResize, _pivotChanged;
        private Point _pivotDown;
        private Rectangle _pivotOrigRect;
        private int _pivotOrigW, _pivotOrigH;

        public SheetEditor()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = Color.White;
            TabStop = true;
            _calc = new CalcEngine(_wb);

            _edit = new TextBox();
            _edit.BorderStyle = BorderStyle.FixedSingle;
            _edit.Visible = false;
            _edit.Font = Theme.F(10f);
            _edit.KeyDown += EditKeyDown;
            _edit.LostFocus += (s, e) => { if (_editing) CommitEdit(false); };
            Controls.Add(_edit);
            BuildMetrics();
        }

        public EditorKind Kind { get { return EditorKind.Sheet; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty != 0; } }
        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }
        public string SuggestedExt { get { return ".xlsx"; } }
        public string DefaultFileName { get { return Lang.S("未命名表格"); } }
        public Workbook Workbook { get { return _wb; } }

        public event EventHandler StateChanged;

        public string StatusInfo
        {
            get
            {
                string addr = SheetUtil.ColumnName(_activeCol) + (_activeRow + 1);
                int r1 = Math.Min(_anchorRow, _activeRow), r2 = Math.Max(_anchorRow, _activeRow);
                int c1 = Math.Min(_anchorCol, _activeCol), c2 = Math.Max(_anchorCol, _activeCol);
                string range = (r1 == r2 && c1 == c2) ? "" : Lang.F("   ·   选区 {0}×{1}", r2 - r1 + 1, c2 - c1 + 1);
                string stats = "";
                if (r1 != r2 || c1 != c2)
                {
                    double sum = 0;
                    int nums = 0;
                    for (int r = r1; r <= r2; r++)
                    {
                        for (int c = c1; c <= c2; c++)
                        {
                            var v = _calc.EvalCell(_wb.Current, r, c);
                            double? n = _calc.TryNumber(v);
                            if (n.HasValue) { sum += n.Value; nums++; }
                        }
                    }
                    if (nums > 0)
                        stats = Lang.F("   ·   数值 {0}   求和 {1}   平均 {2}", nums, SheetUtil.Number(sum, 2), SheetUtil.Number(sum / nums, 2));
                }
                string zoom = Math.Abs(_sheetZoom - 1f) < 0.01f ? "" : Lang.F("   ·   缩放 {0}%", (int)Math.Round(_sheetZoom * 100));
                string chart = _activeChart == null ? "" : "   ·   " + _activeChart.KindName + "：" + (_activeChart.Title ?? "");
                string pivot = _activePivot == null ? "" : "   ·   透视表：" + (_activePivot.Title ?? "");
                return _wb.Current.Name + "   ·   " + addr + range + stats + zoom + chart + pivot;
            }
        }

        public void NewBlank()
        {
            _wb = Workbook.CreateEmpty();
            _calc = new CalcEngine(_wb);
            _activeRow = 0; _activeCol = 0; _anchorRow = 0; _anchorCol = 0;
            _scrollX = 0; _scrollY = 0; _dirty = 0;
            _undo.Clear(); _redo.Clear();
            EndEditSilently();
            RaiseState();
            Invalidate();
        }

        public void LoadFile(string path)
        {
            _wb = XlsxIO.Load(path);
            _calc = new CalcEngine(_wb);
            _activeRow = 0; _activeCol = 0; _anchorRow = 0; _anchorCol = 0;
            _scrollX = 0; _scrollY = 0; _dirty = 0;
            _undo.Clear(); _redo.Clear();
            EndEditSilently();
            RaiseState();
            Invalidate();
        }

        public void SaveTo(string path)
        {
            string ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".csv" || ext == ".tsv") NovaOffice.IO.CsvIO.Save(_wb, path);
            else XlsxIO.Save(_wb, path);
            _dirty = 0;
            RaiseState();
        }

        public void Undo()
        {
            if (_undo.Count == 0) return;
            try { _redo.Add(XlsxIO.ToBytes(_wb)); } catch { }
            var state = _undo[_undo.Count - 1];
            _undo.RemoveAt(_undo.Count - 1);
            Restore(state);
        }

        public void Redo()
        {
            if (_redo.Count == 0) return;
            try { _undo.Add(XlsxIO.ToBytes(_wb)); } catch { }
            var state = _redo[_redo.Count - 1];
            _redo.RemoveAt(_redo.Count - 1);
            Restore(state);
        }

        private void Restore(byte[] state)
        {
            try
            {
                _wb = XlsxIO.FromBytes(state);
                _calc = new CalcEngine(_wb);
            }
            catch { return; }
            _dirty = 1;
            _activeRow = Math.Min(_activeRow, Math.Max(0, _wb.Current.UsedRows));
            _activeCol = Math.Min(_activeCol, Math.Max(0, _wb.Current.UsedCols));
            _anchorRow = _activeRow;
            _anchorCol = _activeCol;
            RaiseState();
            Invalidate();
        }

        public void ZoomIn()
        {
            if (_sheetZoom >= 2.0f) return;
            _sheetZoom = Math.Min(2.0f, _sheetZoom + 0.1f);
            BuildMetrics();
            EnsureActiveVisible();
            RaiseState();
            Invalidate();
        }

        public void ZoomOut()
        {
            if (_sheetZoom <= 0.5f) return;
            _sheetZoom = Math.Max(0.5f, _sheetZoom - 0.1f);
            BuildMetrics();
            EnsureActiveVisible();
            RaiseState();
            Invalidate();
        }

        public void ResetZoom()
        {
            _sheetZoom = 1f;
            BuildMetrics();
            EnsureActiveVisible();
            RaiseState();
            Invalidate();
        }
        public void MarkDirty() { _dirty = 1; RaiseState(); Invalidate(); }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }

        private void RecordUndo(bool force)
        {
            int now = Environment.TickCount;
            if (force || Math.Abs(now - _lastEditTick) > 900)
            {
                try { _undo.Add(XlsxIO.ToBytes(_wb)); } catch { }
                if (_undo.Count > 30) _undo.RemoveAt(0);
                _redo.Clear();
            }
            _lastEditTick = now;
        }

        private void MarkEdited()
        {
            _dirty = 1;
            _calc.Clear();
            _maxRows = Math.Max(220, _wb.Current.UsedRows + 30);
            _maxCols = Math.Max(28, _wb.Current.UsedCols + 6);
            foreach (var m in _wb.Current.Merges)
            {
                _maxRows = Math.Max(_maxRows, m.R2 + 2);
                _maxCols = Math.Max(_maxCols, m.C2 + 2);
            }
            RaiseState();
            Invalidate();
        }

        private int ColWidth(int col)
        {
            int w;
            if (!_colWidths.TryGetValue(col, out w)) w = DefaultColW;
            return Math.Max(18, (int)Math.Round(w * _sheetZoom));
        }

        private void BuildMetrics()
        {
            _maxRows = Math.Max(220, _wb.Current.UsedRows + 30);
            _maxCols = Math.Max(28, _wb.Current.UsedCols + 6);
            foreach (var m in _wb.Current.Merges)
            {
                if (_maxRows < m.R2 + 2) _maxRows = m.R2 + 2;
                if (_maxCols < m.C2 + 2) _maxCols = m.C2 + 2;
            }
            foreach (var ch in _wb.Current.Charts)
            {
                if (_maxRows < ch.AnchorRow + 1) _maxRows = ch.AnchorRow + 1;
                if (_maxCols < ch.AnchorCol + 1) _maxCols = ch.AnchorCol + 1;
            }
            _colLeft = new int[_maxCols + 2];
            int x = 0;
            for (int i = 0; i <= _maxCols; i++)
            {
                _colLeft[i] = x;
                x += ColWidth(i);
            }
            _colLeft[_maxCols + 1] = x;
        }

        private int GridWidth
        {
            get
            {
                if (_colLeft.Length < _maxCols + 2) BuildMetrics();
                return _colLeft[_maxCols + 1];
            }
        }
        private int GridHeight { get { return RowY(_maxRows); } }
        private int ViewW { get { return Math.Max(50, Width - HeaderW - 10); } }
        private int ViewH { get { return Math.Max(50, Height - FormulaH - HeaderH - TabH - 8); } }
        private int MaxScrollX { get { return Math.Max(0, GridWidth - ViewW); } }
        private int MaxScrollY { get { return Math.Max(0, GridHeight - ViewH); } }

        // ---------------- 绘制 ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.Clear(Color.White);
            BuildMetrics();
            ClampScroll();

            var sheet = _wb.Current;
            int selR1 = Math.Min(_anchorRow, _activeRow), selR2 = Math.Max(_anchorRow, _activeRow);
            int selC1 = Math.Min(_anchorCol, _activeCol), selC2 = Math.Max(_anchorCol, _activeCol);

            DrawFormulaBar(g, sheet);
            DrawHeaders(g, selR1, selR2, selC1, selC2);
            DrawCells(g, sheet, selR1, selR2, selC1, selC2);
            DrawTabs(g);
            DrawScrollbars(g);
            UpdateEditBounds();
        }

        private void DrawFormulaBar(Graphics g, SheetModel sheet)
        {
            var rect = new Rectangle(0, 0, Width, FormulaH);
            using (var b = new SolidBrush(Color.FromArgb(251, 252, 253))) g.FillRectangle(b, rect);
            using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 0, FormulaH - 1, Width, FormulaH - 1);

            var addr = new Rectangle(8, 6, 78, 22);
            Theme.FillRound(g, addr, 5, Color.White);
            Theme.DrawRound(g, addr, 5, Theme.Line, 1);
            Theme.UiText(g, SheetUtil.ColumnName(_activeCol) + (_activeRow + 1), Theme.N(9f, FontStyle.Bold), Theme.Ink,
                new Rectangle(addr.X + 8, addr.Y, addr.Width - 16, addr.Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 94, 10, 94, FormulaH - 10);

            string formula = "";
            var cell = sheet.Peek(_activeRow, _activeCol);
            if (cell != null) formula = cell.Raw;
            if (formula.Length == 0 && cell == null) formula = "";
            Theme.UiText(g, formula, Theme.F(9.5f), formula.StartsWith("=") ? Theme.AccentDark : Theme.Text,
                new Rectangle(104, 4, Math.Max(50, Width - 120), FormulaH - 8), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }

        private void DrawHeaders(Graphics g, int selR1, int selR2, int selC1, int selC2)
        {
            int top = FormulaH + HeaderH;
            int frzRows = _wb.Current.FreezeRows;
            int frzCols = _wb.Current.FreezeCols;
            int frzH = RowY(frzRows);
            int frzW = frzCols > 0 ? CellSpanWidth(0, frzCols - 1) : 0;
            var corner = new Rectangle(0, FormulaH, HeaderW, HeaderH);
            using (var b = new SolidBrush(Color.FromArgb(243, 245, 248))) g.FillRectangle(b, corner);

            var colBand = new Rectangle(HeaderW, FormulaH, Width - HeaderW, HeaderH);
            using (var b = new SolidBrush(Color.FromArgb(247, 248, 250))) g.FillRectangle(b, colBand);

            var rowBand = new Rectangle(0, top, HeaderW, Math.Max(0, Height - top - TabH));
            using (var b = new SolidBrush(Color.FromArgb(247, 248, 250))) g.FillRectangle(b, rowBand);

            using (var pen = new Pen(Theme.Line))
            {
                g.DrawLine(pen, 0, FormulaH + HeaderH - 1, Width, FormulaH + HeaderH - 1);
                g.DrawLine(pen, HeaderW - 1, FormulaH, HeaderW - 1, Height);
            }

            // 列头
            for (int c = 0; c < frzCols; c++)
            {
                int x = HeaderW + _colLeft[c];
                int w = ColWidth(c);
                if (c >= selC1 && c <= selC2)
                {
                    using (var b = new SolidBrush(Theme.AccentSoft))
                        g.FillRectangle(b, x + 1, FormulaH + 1, w - 1, HeaderH - 2);
                }
                using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, x, FormulaH, x, FormulaH + HeaderH);
                bool active = c == _activeCol;
                Theme.UiText(g, SheetUtil.ColumnName(c), Theme.N(8.5f, active ? FontStyle.Bold : FontStyle.Regular),
                    active ? Theme.AccentDark : Theme.Muted,
                    new Rectangle(x, FormulaH, w, HeaderH), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
            int startCol = 0;
            while (startCol < _maxCols && HeaderW + _colLeft[startCol] - _scrollX + ColWidth(startCol) <= HeaderW) startCol++;
            for (int c = startCol; c < _maxCols; c++)
            {
                if (c < frzCols) continue;
                int x = HeaderW + _colLeft[c] - _scrollX;
                int w = ColWidth(c);
                if (x > Width) break;
                if (frzCols > 0 && x < HeaderW + frzW) continue;
                if (c >= selC1 && c <= selC2)
                {
                    using (var b = new SolidBrush(Theme.AccentSoft))
                        g.FillRectangle(b, x + 1, FormulaH + 1, w - 1, HeaderH - 2);
                }
                using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, x, FormulaH, x, FormulaH + HeaderH);
                bool active = c == _activeCol;
                Theme.UiText(g, SheetUtil.ColumnName(c), Theme.N(8.5f, active ? FontStyle.Bold : FontStyle.Regular),
                    active ? Theme.AccentDark : Theme.Muted,
                    new Rectangle(x, FormulaH, w, HeaderH), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }

            // 行号
            int top2 = FormulaH + HeaderH;
            for (int r = 0; r < frzRows; r++)
            {
                int y = top2 + RowY(r);
                if (r >= selR1 && r <= selR2)
                {
                    using (var b = new SolidBrush(Theme.AccentSoft))
                        g.FillRectangle(b, 1, y + 1, HeaderW - 2, RowH - 1);
                }
                using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 0, y, HeaderW, y);
                bool active = r == _activeRow;
                Theme.UiText(g, (r + 1).ToString(), Theme.N(8.5f, active ? FontStyle.Bold : FontStyle.Regular),
                    active ? Theme.AccentDark : Theme.Muted,
                    new Rectangle(0, y, HeaderW - 4, RowH), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            }
            int startRow = Math.Max(frzRows, RowAtY(_scrollY));
            for (int r = startRow; r < _maxRows; r++)
            {
                if (_wb.Current.IsRowHidden(r)) continue;
                int y = top2 + RowY(r) - _scrollY;
                if (y > Height - TabH) break;
                if (y + RowH < top2) continue;
                if (frzRows > 0 && y < top2 + frzH) continue;
                if (r >= selR1 && r <= selR2)
                {
                    using (var b = new SolidBrush(Theme.AccentSoft))
                        g.FillRectangle(b, 1, y + 1, HeaderW - 2, RowH - 1);
                }
                using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 0, y, HeaderW, y);
                bool active = r == _activeRow;
                Theme.UiText(g, (r + 1).ToString(), Theme.N(8.5f, active ? FontStyle.Bold : FontStyle.Regular),
                    active ? Theme.AccentDark : Theme.Muted,
                    new Rectangle(0, y, HeaderW - 4, RowH), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            }

            Theme.UiText(g, "", Theme.F(8f), Theme.Muted, corner, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            Icons.Draw(g, "sheet", new RectangleF(HeaderW / 2 - 7, FormulaH + 6, 14, 14), Theme.Muted);
        }

        private void DrawCells(Graphics g, SheetModel sheet, int selR1, int selR2, int selC1, int selC2)
        {
            int left = HeaderW;
            int top = FormulaH + HeaderH;
            var clip = new Rectangle(left, top, Math.Max(0, Width - left - 10), Math.Max(0, Height - top - TabH - 10));
            if (clip.Width <= 0 || clip.Height <= 0) return;
            Rectangle bodyClip = clip;
            int freezeW = sheet.FreezeCols > 0 ? CellSpanWidth(0, sheet.FreezeCols - 1) : 0;
            int freezeH = RowY(sheet.FreezeRows);
            int freezeBottom = top + freezeH;
            if (freezeW > 0 || freezeH > 0)
                bodyClip = new Rectangle(clip.Left + freezeW, clip.Top + freezeH,
                    Math.Max(0, clip.Width - freezeW), Math.Max(0, clip.Height - freezeH));
            g.SetClip(bodyClip);

            int startCol = Math.Max(0, FindFirstCol());
            int startRow = Math.Max(0, RowAtY(_scrollY));
            var condRanges = BuildConditionRanges(sheet);

            // 背景
            for (int r = startRow; r < _maxRows; r++)
            {
                if (sheet.IsRowHidden(r)) continue;
                int y = top + RowY(r) - _scrollY;
                if (y > clip.Bottom) break;
                if (y + RowH < clip.Top) continue;
                if (sheet.FreezeRows > 0 && r >= sheet.FreezeRows && y < freezeBottom) continue;
                for (int c = startCol; c < _maxCols; c++)
                {
                    int x = left + _colLeft[c] - _scrollX;
                    if (x > clip.Right) break;
                    int w = ColWidth(c);
                    var cell = sheet.Peek(r, c);
                    Color? bg = cell != null ? cell.Style.Bg : null;
                    if (bg.HasValue)
                    {
                        using (var b = new SolidBrush(bg.Value)) g.FillRectangle(b, x, y, w, RowH);
                    }
                    float bar;
                    var cond = ConditionalBg(sheet, r, c, condRanges, out bar);
                    if (cond.A > 0)
                    {
                        using (var b = new SolidBrush(cond)) g.FillRectangle(b, x + 1, y + 1, Math.Max(1, w - 1), RowH - 1);
                    }
                    if (bar > 0)
                    {
                        var rule = sheet.ConditionAt(r, c);
                        Color barColor = rule == null ? Theme.Accent : rule.Color;
                        int bw = Math.Max(2, (int)((w - 4) * bar));
                        using (var b = new SolidBrush(Color.FromArgb(150, barColor)))
                            g.FillRectangle(b, x + 2, y + 3 + (RowH - 7) / 2, bw, Math.Max(2, RowH - 7));
                    }
                    if (sheet.CommentAt(r, c) != null)
                    {
                        using (var b = new SolidBrush(Color.FromArgb(214, 48, 48)))
                        {
                            var tri = new Point[] {
                                new Point(x + w - 3, y + 3),
                                new Point(x + w - 12, y + 3),
                                new Point(x + w - 3, y + 12)
                            };
                            g.FillPolygon(b, tri);
                        }
                    }
                }
            }

            // 网格线
            using (var pen = new Pen(Color.FromArgb(231, 234, 238)))
            {
                for (int c = startCol; c < _maxCols; c++)
                {
                    int x = left + _colLeft[c] - _scrollX;
                    if (x > clip.Right) break;
                    g.DrawLine(pen, x, clip.Top, x, clip.Bottom);
                }
                for (int r = startRow; r < _maxRows; r++)
                {
                    int y = top + RowY(r) - _scrollY;
                    if (y > clip.Bottom) break;
                    if (sheet.FreezeRows > 0 && r >= sheet.FreezeRows && y < freezeBottom) continue;
                    g.DrawLine(pen, clip.Left, y, clip.Right, y);
                }
            }

            // 合并单元格：覆盖内部网格线并画边框
            DrawMergeMasks(g, sheet, left, top, clip);

            // 单元格文本
            for (int r = startRow; r < _maxRows; r++)
            {
                if (sheet.IsRowHidden(r)) continue;
                int y = top + RowY(r) - _scrollY;
                if (y > clip.Bottom) break;
                if (y + RowH < clip.Top) continue;
                if (sheet.FreezeRows > 0 && r >= sheet.FreezeRows && y < freezeBottom) continue;
                for (int c = startCol; c < _maxCols; c++)
                {
                    int x = left + _colLeft[c] - _scrollX;
                    if (x > clip.Right) break;
                    int w = ColWidth(c);
                    var mr = sheet.MergeAt(r, c);
                    if (mr != null && !mr.IsAnchor(r, c)) continue;
                    int mw = w, mh = RowH;
                    if (mr != null)
                    {
                        mw = CellSpanWidth(mr.C1, mr.C2);
                        mh = (RowY(mr.R2 + 1) - RowY(mr.R1));
                    }
                    var cell = sheet.Peek(r, c);
                    if (cell == null || cell.Raw.Length == 0) continue;

                    string text = _calc.Display(sheet, r, c);
                    if (text.Length == 0) continue;

                    var st = cell.Style;
                    var font = Theme.F(9.5f, (st.Bold ? FontStyle.Bold : FontStyle.Regular) | (st.Italic ? FontStyle.Italic : FontStyle.Regular));
                    Color fg = st.Fg ?? Theme.Ink;
                    bool numeric = IsNumeric(sheet, r, c, cell);
                    TextFormatFlags flags = TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;
                    if (st.Align == CellAlign.Center) flags |= TextFormatFlags.HorizontalCenter;
                    else if (st.Align == CellAlign.Right || (numeric && st.Align == CellAlign.Left)) flags |= TextFormatFlags.Right;
                    else flags |= TextFormatFlags.Left;

                    var cellRect = new Rectangle(x + 3, y, mw - 6, mh);
                    g.SetClip(new Rectangle(x + 1, y + 1, Math.Max(1, mw - 2), Math.Max(1, mh - 1)), CombineMode.Intersect);
                    TextRenderer.DrawText(g, text, font, cellRect, fg, flags);
                    g.SetClip(bodyClip);
                }
            }

            // 内嵌图表（浮在单元格之上）
            foreach (var chart in sheet.Charts)
            {
                var cr = ChartScreenRect(chart);
                if (cr.Right < clip.Left || cr.Bottom < clip.Top || cr.Left > clip.Right || cr.Top > clip.Bottom) continue;
                var oldClip = g.Clip;
                g.SetClip(clip);
                try { ChartRender.Paint(g, sheet, chart, _calc, cr, ReferenceEquals(chart, _activeChart)); }
                catch { }
                g.Clip = oldClip;
            }

            // 内嵌透视表（后插入，覆盖在图表之上）
            foreach (var pv in sheet.Pivots)
            {
                var pr = PivotScreenRect(pv);
                if (pr.Right < clip.Left || pr.Bottom < clip.Top || pr.Left > clip.Right || pr.Top > clip.Bottom) continue;
                var oldClip = g.Clip;
                g.SetClip(clip);
                try { PivotRender.Paint(g, sheet, pv, _calc, pr, ReferenceEquals(pv, _activePivot)); }
                catch { }
                g.Clip = oldClip;
            }
            DrawFrozenOverlay(g, sheet, left, top, clip);

            // 选区
            if (selR1 <= selR2 && selC1 <= selC2)
            {
                int x1, y1, x2, y2;
                CellScreenRect(sheet, selR1, selC1, out x1, out y1);
                int fc = sheet.FreezeCols, fr = sheet.FreezeRows;
                if (selC2 < fc || selC1 >= fc) x2 = x1 + CellSpanWidth(selC1, selC2);
                else { CellScreenRect(sheet, selR1, selC2, out x2, out y2); x2 += ColWidth(selC2); }
                if (selR2 < fr || selR1 >= fr) y2 = y1 + (RowY(selR2 + 1) - RowY(selR1));
                else { int tmp; CellScreenRect(sheet, selR2, selC1, out tmp, out y2); y2 += RowH; }
                using (var b = new SolidBrush(Color.FromArgb(40, 74, 134, 255)))
                    g.FillRectangle(b, x1, y1, x2 - x1, y2 - y1);
                using (var pen = new Pen(Color.FromArgb(120, 74, 134, 255)))
                    g.DrawRectangle(pen, x1, y1, x2 - x1 - 1, y2 - y1 - 1);
            }

            // 活动单元格
            var activeMerge = sheet.MergeAt(_activeRow, _activeCol);
            int ar = activeMerge == null ? _activeRow : activeMerge.R1;
            int ac = activeMerge == null ? _activeCol : activeMerge.C1;
            int ax, ay;
            CellScreenRect(sheet, ar, ac, out ax, out ay);
            int aw = activeMerge == null ? ColWidth(_activeCol) : CellSpanWidth(activeMerge.C1, activeMerge.C2);
            int ah = activeMerge == null ? RowH : (RowY(activeMerge.R2 + 1) - RowY(activeMerge.R1));
            using (var pen = new Pen(Theme.AccentDark, 2))
                g.DrawRectangle(pen, ax, ay, aw - 1, ah - 1);

            // 最后一层保护：冻结区域必须在最上层
            DrawFrozenOverlay(g, sheet, left, top, clip);
            using (var pen = new Pen(Theme.AccentDark, 2))
                g.DrawRectangle(pen, ax, ay, aw - 1, ah - 1);

            g.ResetClip();
        }

        private int FindFirstCol()
        {
            int c = 0;
            while (c < _maxCols && HeaderW + _colLeft[c] - _scrollX + ColWidth(c) <= HeaderW) c++;
            return c;
        }

        private int CellSpanWidth(int c1, int c2)
        {
            int w = 0;
            for (int c = c1; c <= c2 && c <= _maxCols; c++) w += ColWidth(c);
            return w;
        }

        private void DrawMergeMasks(Graphics g, SheetModel sheet, int left, int top, Rectangle clip)
        {
            foreach (var m in sheet.Merges)
            {
                int x = left + _colLeft[Math.Min(m.C1, _maxCols)] - _scrollX;
                int y = top + RowY(m.R1) - _scrollY;
                int w = CellSpanWidth(m.C1, m.C2);
                int h = RowY(m.R2 + 1) - RowY(m.R1);
                if (x > clip.Right || y > clip.Bottom || x + w < clip.Left || y + h < clip.Top) continue;

                var cell = sheet.Peek(m.R1, m.C1);
                Color bg = cell != null && cell.Style.Bg.HasValue ? cell.Style.Bg.Value : Color.White;
                using (var b = new SolidBrush(bg)) g.FillRectangle(b, x + 1, y + 1, Math.Max(1, w - 2), Math.Max(1, h - 2));
                using (var p = new Pen(Color.FromArgb(205, 211, 219)))
                    g.DrawRectangle(p, x, y, Math.Max(1, w - 1), Math.Max(1, h - 1));
            }
        }

        private void CellScreenRect(SheetModel sheet, int r, int c, out int x, out int y)
        {
            x = HeaderW + _colLeft[Math.Min(c, _maxCols)] - (c < sheet.FreezeCols ? 0 : _scrollX);
            y = FormulaH + HeaderH + RowY(r) - (r < sheet.FreezeRows ? 0 : _scrollY);
        }

        public Rectangle ChartScreenRect(SheetChart chart)
        {
            int c = Math.Min(Math.Max(0, chart.AnchorCol), _maxCols);
            int r = Math.Min(Math.Max(0, chart.AnchorRow), _maxRows - 1);
            int x = HeaderW + _colLeft[c] - _scrollX + 8;
            int y = FormulaH + HeaderH + RowY(r) - _scrollY + 8;
            return new Rectangle(x, y, Math.Max(80, (int)(chart.Width * _sheetZoom)), Math.Max(60, (int)(chart.Height * _sheetZoom)));
        }

        public SheetChart ActiveChart { get { return _activeChart; } }
        public int ChartCount { get { return _wb.Current.Charts.Count; } }

        public SheetChart AddChart(SheetChartKind kind, string title)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            if (r1 == r2 && c1 == c2) return null;
            RecordUndo(true);
            var ch = new SheetChart
            {
                Kind = kind,
                Title = string.IsNullOrWhiteSpace(title) ? "NOVA 图表" : title.Trim(),
                R1 = r1, C1 = c1, R2 = r2, C2 = c2,
                AnchorRow = r1, AnchorCol = c2 + 2
            };
            _wb.Current.Charts.Add(ch);
            _activeChart = ch;
            BuildMetrics();
            MarkEdited();
            Invalidate();
            RaiseState();
            return ch;
        }

        public bool UpdateActiveChart(SheetChartKind kind, string title, bool legend)
        {
            if (_activeChart == null) return false;
            RecordUndo(true);
            _activeChart.Kind = kind;
            _activeChart.Title = (title ?? "").Trim();
            _activeChart.ShowLegend = legend;
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool DeleteActiveChart()
        {
            if (_activeChart == null) return false;
            RecordUndo(true);
            _wb.Current.Charts.Remove(_activeChart);
            _activeChart = null;
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public Rectangle PivotScreenRect(SheetPivot p)
        {
            int c = Math.Min(Math.Max(0, p.AnchorCol), _maxCols);
            int r = Math.Min(Math.Max(0, p.AnchorRow), _maxRows - 1);
            int x = HeaderW + _colLeft[c] - _scrollX + 8;
            int y = FormulaH + HeaderH + RowY(r) - _scrollY + 8;
            return new Rectangle(x, y, Math.Max(120, (int)(p.Width * _sheetZoom)), Math.Max(90, (int)(p.Height * _sheetZoom)));
        }

        public SheetPivot ActivePivot { get { return _activePivot; } }
        public int PivotCount { get { return _wb.Current.Pivots.Count; } }
        public CalcEngine Calculator { get { return _calc; } }
        public SheetModel CurrentSheet { get { return _wb.Current; } }

        public void GetSelection(out int r1, out int c1, out int r2, out int c2)
        {
            SelectionRange(out r1, out c1, out r2, out c2);
        }

        public SheetFilter FilterInfo { get { return _wb.Current.Filter; } }

        public bool ApplyFilter(int column, List<string> allowed)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            if (r2 - r1 < 1) return false;
            if (column < c1 || column > c2) column = c1;
            RecordUndo(true);
            var f = _wb.Current.Filter;
            if (f == null)
            {
                f = new SheetFilter();
                _wb.Current.Filter = f;
            }
            f.R1 = r1; f.R2 = r2; f.C1 = c1; f.C2 = c2;
            f.Column = column;
            f.Allowed.Clear();
            if (allowed != null) foreach (string s in allowed) f.Allowed.Add((s ?? "").Trim());
            MoveActiveToVisible();
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public void ClearFilter()
        {
            if (_wb.Current.Filter == null) return;
            RecordUndo(true);
            _wb.Current.Filter = null;
            BuildMetrics();
            MarkEdited();
            Invalidate();
            RaiseState();
        }

        private void MoveActiveToVisible()
        {
            if (!_wb.Current.IsRowHidden(_activeRow)) return;
            var f = _wb.Current.Filter;
            for (int r = f.R1 + 1; r <= f.R2; r++)
            {
                if (!_wb.Current.IsRowHidden(r)) { _activeRow = r; _activeCol = f.Column; return; }
            }
        }

        public SheetPivot AddPivot(SheetPivot config)
        {
            if (config == null) return null;
            RecordUndo(true);
            _wb.Current.Pivots.Add(config);
            _activePivot = config;
            _activeChart = null;
            BuildMetrics();
            MarkEdited();
            Invalidate();
            RaiseState();
            return config;
        }

        public bool UpdateActivePivot(SheetPivot config)
        {
            if (_activePivot == null || config == null) return false;
            RecordUndo(true);
            _activePivot.Title = config.Title;
            _activePivot.R1 = config.R1; _activePivot.R2 = config.R2;
            _activePivot.C1 = config.C1; _activePivot.C2 = config.C2;
            _activePivot.RowField = config.RowField;
            _activePivot.ColField = config.ColField;
            _activePivot.ValueField = config.ValueField;
            _activePivot.Agg = config.Agg;
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool RefreshActivePivot()
        {
            if (_activePivot == null) return false;
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool DeleteActivePivot()
        {
            if (_activePivot == null) return false;
            RecordUndo(true);
            _wb.Current.Pivots.Remove(_activePivot);
            _activePivot = null;
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        private bool HitPivot(int x, int y)
        {
            foreach (var pv in _wb.Current.Pivots)
            {
                if (PivotScreenRect(pv).Contains(x, y))
                {
                    _activePivot = pv;
                    _activeChart = null;
                    Invalidate();
                    RaiseState();
                    return true;
                }
            }
            if (_activePivot != null)
            {
                _activePivot = null;
                RaiseState();
            }
            return false;
        }

        private bool HitChart(int x, int y)
        {
            foreach (var ch in _wb.Current.Charts)
            {
                if (ChartScreenRect(ch).Contains(x, y))
                {
                    _activeChart = ch;
                    _activePivot = null;
                    Invalidate();
                    RaiseState();
                    return true;
                }
            }
            if (_activeChart != null)
            {
                _activeChart = null;
                RaiseState();
            }
            return false;
        }

        private void DrawFrozenOverlay(Graphics g, SheetModel sheet, int left, int top, Rectangle clip)
        {
            int fc = sheet.FreezeCols, fr = sheet.FreezeRows;
            if (fc <= 0 && fr <= 0) return;
            g.SetClip(clip);
            int fw = fc > 0 ? CellSpanWidth(0, fc - 1) : 0;
            int fh = RowY(fr);

            if (fr > 0)
            {
                using (var b = new SolidBrush(Color.White))
                    g.FillRectangle(b, clip.Left, clip.Top, clip.Width, Math.Min(fh, clip.Height));
                int startCol = Math.Max(0, FindFirstCol());
                for (int r = 0; r < fr; r++)
                    for (int c = startCol; c < _maxCols; c++)
                    {
                        if (c < fc) continue;
                        int x = left + _colLeft[c] - _scrollX;
                        if (x > clip.Right) break;
                        if (x + ColWidth(c) < left + fw) continue;
                        DrawFrozenCell(g, sheet, r, c, x, top + RowY(r), ColWidth(c), RowH, clip);
                    }
                for (int r = 0; r < fr; r++)
                    for (int c = 0; c < fc; c++)
                        DrawFrozenCell(g, sheet, r, c, left + _colLeft[c], top + RowY(r), ColWidth(c), RowH, clip);
            }

            if (fc > 0)
            {
                int y0 = top + fh;
                using (var b = new SolidBrush(Color.White))
                    g.FillRectangle(b, clip.Left, y0, Math.Min(fw, clip.Width), Math.Max(0, clip.Height - fh));
                int startRow = Math.Max(fr, RowAtY(_scrollY));
                for (int r = startRow; r < _maxRows; r++)
                {
                    int y = top + RowY(r) - _scrollY;
                    if (y > clip.Bottom) break;
                    if (y + RowH < y0) continue;
                    for (int c = 0; c < fc; c++)
                        DrawFrozenCell(g, sheet, r, c, left + _colLeft[c], y, ColWidth(c), RowH, clip);
                }
            }

            using (var pen = new Pen(Theme.Accent, 2))
            {
                if (fr > 0) g.DrawLine(pen, left, top + fh - 1, clip.Right, top + fh - 1);
                if (fc > 0) g.DrawLine(pen, left + fw - 1, top, left + fw - 1, clip.Bottom);
            }
        }

        private void DrawFrozenCell(Graphics g, SheetModel sheet, int r, int c, int x, int y, int w, int h, Rectangle clip)
        {
            var m = sheet.MergeAt(r, c);
            if (m != null)
            {
                if (!m.IsAnchor(r, c)) return;
                if ((m.R2 >= sheet.FreezeRows && m.R1 < sheet.FreezeRows) ||
                    (m.C2 >= sheet.FreezeCols && m.C1 < sheet.FreezeCols)) return;
                w = CellSpanWidth(m.C1, m.C2);
                h = RowY(m.R2 + 1) - RowY(m.R1);
            }
            var cell = sheet.Peek(r, c);
            var bg = cell != null && cell.Style.Bg.HasValue ? cell.Style.Bg.Value : Color.Transparent;
            if (bg.A > 0) using (var b = new SolidBrush(bg)) g.FillRectangle(b, x, y, w, h);
            if (m != null)
            {
                using (var p = new Pen(Color.FromArgb(205, 211, 219)))
                    g.DrawRectangle(p, x, y, Math.Max(1, w - 1), Math.Max(1, h - 1));
            }

            using (var pen = new Pen(Color.FromArgb(231, 234, 238)))
            {
                g.DrawLine(pen, x, y, x, y + h);
                g.DrawLine(pen, x, y, x + w, y);
            }

            if (cell == null || cell.Raw.Length == 0) return;
            string text = _calc.Display(sheet, r, c);
            if (text.Length == 0) return;
            var st = cell.Style;
            var font = Theme.F(9.5f, (st.Bold ? FontStyle.Bold : FontStyle.Regular) | (st.Italic ? FontStyle.Italic : FontStyle.Regular));
            Color fg = st.Fg ?? Theme.Ink;
            bool numeric = IsNumeric(sheet, r, c, cell);
            TextFormatFlags flags = TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;
            if (st.Align == CellAlign.Center) flags |= TextFormatFlags.HorizontalCenter;
            else if (st.Align == CellAlign.Right || (numeric && st.Align == CellAlign.Left)) flags |= TextFormatFlags.Right;
            else flags |= TextFormatFlags.Left;
            var old = g.Clip;
            g.SetClip(new Rectangle(x + 1, y + 1, Math.Max(1, w - 2), Math.Max(1, h - 1)));
            TextRenderer.DrawText(g, text, font, new Rectangle(x + 3, y, Math.Max(1, w - 6), h), fg, flags);
            g.Clip = old;
        }

        private bool IsNumeric(SheetModel sheet, int r, int c, Cell cell)
        {
            string raw = cell.Raw ?? "";
            if (raw.StartsWith("="))
            {
                object v = _calc.EvalCell(sheet, r, c);
                return v is double;
            }
            double d;
            return double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out d);
        }

        private void DrawTabs(Graphics g)
        {
            int y = Height - TabH;
            using (var b = new SolidBrush(Color.FromArgb(251, 252, 253))) g.FillRectangle(b, 0, y, Width, TabH);
            using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, 0, y, Width, y);

            int x = 12;
            for (int i = 0; i < _wb.Sheets.Count; i++)
            {
                var sh = _wb.Sheets[i];
                bool active = i == _wb.Active;
                int w = Math.Max(100, Theme.Measure(g, sh.Name, Theme.F(8.5f)) + 46);
                var rect = new Rectangle(x, y + 4, w, TabH - 8);

                if (active)
                {
                    Theme.FillRound(g, rect, 4, Color.White);
                    using (var b = new SolidBrush(Theme.AccentDark))
                        g.FillRectangle(b, rect.X + 10, y + TabH - 3, rect.Width - 20, 2);
                }
                Icons.Draw(g, "sheet", new RectangleF(rect.X + 8, rect.Y + (rect.Height - 13) / 2f, 13, 13), active ? Theme.Ink : Theme.Muted);
                Theme.UiText(g, Theme.Ellipsis(g, sh.Name, Theme.F(8.5f, active ? FontStyle.Bold : FontStyle.Regular), w - 34),
                    Theme.F(8.5f, active ? FontStyle.Bold : FontStyle.Regular), active ? Theme.Text : Theme.Muted,
                    new Rectangle(rect.X + 26, rect.Y, w - 32, rect.Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                x += w + 4;
            }

            var add = new Rectangle(x + 2, y + 6, 22, TabH - 12);
            Theme.FillRound(g, add, 4, Theme.Hover);
            Icons.Draw(g, "plus", new RectangleF(add.X + 4, add.Y + 3, 14, 14), Theme.Ink);
        }

        private void DrawScrollbars(Graphics g)
        {
            int top = FormulaH + HeaderH;
            if (MaxScrollY > 0)
            {
                var track = new Rectangle(Width - 9, top, 9, Math.Max(20, Height - top - TabH - 10));
                using (var b = new SolidBrush(Color.FromArgb(240, 242, 245))) g.FillRectangle(b, track);
                float ratio = (float)ViewH / GridHeight;
                int h = Math.Max(28, (int)(track.Height * ratio));
                int travel = track.Height - h;
                int ty = track.Y + (MaxScrollY == 0 ? 0 : (int)(travel * ((float)_scrollY / MaxScrollY)));
                Theme.FillRound(g, new Rectangle(track.X + 2, ty, 5, h), 2, Color.FromArgb(150, 156, 166));
            }
            if (MaxScrollX > 0)
            {
                var track = new Rectangle(HeaderW, Height - TabH - 10, Math.Max(20, Width - HeaderW - 12), 10);
                using (var b = new SolidBrush(Color.FromArgb(240, 242, 245))) g.FillRectangle(b, track);
                float ratio = (float)ViewW / GridWidth;
                int w = Math.Max(28, (int)(track.Width * ratio));
                int travel = track.Width - w;
                int tx = track.X + (MaxScrollX == 0 ? 0 : (int)(travel * ((float)_scrollX / MaxScrollX)));
                Theme.FillRound(g, new Rectangle(tx, track.Y + 2, w, 5), 2, Color.FromArgb(150, 156, 166));
            }
        }

        private void ClampScroll()
        {
            _scrollX = Math.Max(0, Math.Min(MaxScrollX, _scrollX));
            _scrollY = Math.Max(0, Math.Min(MaxScrollY, _scrollY));
        }

        // ---------------- 选择与编辑 ----------------

        private void SetActiveCell(int r, int c, bool extend)
        {
            r = Math.Max(0, Math.Min(_maxRows - 1, r));
            c = Math.Max(0, Math.Min(_maxCols - 1, c));
            if (!extend)
            {
                var m = _wb.Current.MergeAt(r, c);
                if (m != null) { r = m.R1; c = m.C1; }
            }
            _activeRow = r;
            _activeCol = c;
            if (!extend) { _anchorRow = r; _anchorCol = c; }
            EnsureActiveVisible();
            Invalidate();
            RaiseState();
        }

        public void MergeSelection()
        {
            int r1 = Math.Min(_anchorRow, _activeRow), r2 = Math.Max(_anchorRow, _activeRow);
            int c1 = Math.Min(_anchorCol, _activeCol), c2 = Math.Max(_anchorCol, _activeCol);
            if (r1 == r2 && c1 == c2) return;
            RecordUndo(true);
            _wb.Current.MergeCells(r1, c1, r2, c2);
            _activeRow = r1; _activeCol = c1;
            _anchorRow = r1; _anchorCol = c1;
            MarkEdited();
        }

        public void UnmergeSelection()
        {
            var m = _wb.Current.MergeAt(_activeRow, _activeCol);
            if (m == null)
                m = _wb.Current.MergeAt(Math.Min(_anchorRow, _activeRow), Math.Min(_anchorCol, _activeCol));
            if (m == null) return;
            RecordUndo(true);
            _wb.Current.Merges.Remove(m);
            MarkEdited();
        }

        public void FreezeAtActive()
        {
            var sh = _wb.Current;
            sh.FreezeRows = _activeRow;
            sh.FreezeCols = _activeCol;
            MarkEdited();
        }

        public void ClearFreeze()
        {
            _wb.Current.FreezeRows = 0;
            _wb.Current.FreezeCols = 0;
            MarkEdited();
        }

        private void EnsureActiveVisible()
        {
            BuildMetrics();
            int x = HeaderW + _colLeft[_activeCol] - _scrollX;
            int w = ColWidth(_activeCol);
            if (x < HeaderW) _scrollX = Math.Max(0, _colLeft[_activeCol]);
            else if (x + w > Width - 14) _scrollX = Math.Min(MaxScrollX, _colLeft[_activeCol] + w - ViewW);
            int y = FormulaH + HeaderH + RowY(_activeRow) - _scrollY;
            if (y < FormulaH + HeaderH) _scrollY = Math.Max(0, RowY(_activeRow));
            else if (y + RowH > Height - TabH - 12) _scrollY = Math.Min(MaxScrollY, RowY(_activeRow + 1) - ViewH);
            ClampScroll();
        }

        private int HitRow(int y)
        {
            int top = FormulaH + HeaderH;
            return Math.Max(0, Math.Min(_maxRows - 1, RowAtY(y - top + _scrollY)));
        }

        private int HitCol(int x)
        {
            int relative = x - HeaderW + _scrollX;
            if (relative < 0) return 0;
            for (int c = 0; c < _maxCols; c++)
            {
                int w = ColWidth(c);
                if (relative < _colLeft[c] + w) return c;
            }
            return _maxCols - 1;
        }

        private void BeginEdit(int r, int c, string initial, bool selectAll)
        {
            RecordUndo(true);
            _editRow = r;
            _editCol = c;
            _editing = true;
            var cell = _wb.Current.Get(r, c, true);
            _edit.Text = initial != null ? initial : cell.Raw;
            _edit.Visible = true;
            UpdateEditBounds();
            _edit.BringToFront();
            _edit.Focus();
            if (selectAll) _edit.SelectAll();
            else _edit.SelectionStart = _edit.TextLength;
            Invalidate();
        }

        private void UpdateEditBounds()
        {
            if (!_editing) return;
            int x = HeaderW + _colLeft[Math.Min(_editCol, _maxCols)] - _scrollX;
            int y = FormulaH + HeaderH + RowY(_editRow) - _scrollY;
            int w = ColWidth(_editCol);
            _edit.Bounds = new Rectangle(x, y, Math.Max(40, w), RowH);
        }

        private void EditKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                CommitEdit(true);
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Tab)
            {
                CommitEdit(false);
                SetActiveCell(_activeRow, _activeCol + 1, false);
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Escape)
            {
                CancelEdit();
                e.SuppressKeyPress = true;
            }
        }

        private void CommitEdit(bool moveDown)
        {
            if (!_editing || _commitGuard) return;
            string pending = _edit.Text;
            var validation = _wb.Current.ValidationAt(_editRow, _editCol);
            if (validation != null && !pending.TrimStart().StartsWith("=", StringComparison.Ordinal))
            {
                string reason = validation.Check(pending);
                if (reason.Length > 0)
                {
                    MessageBox.Show(this, reason + "\n\n当前规则：" + validation.Description,
                        "数据验证", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _edit.Focus();
                    _edit.SelectAll();
                    return;
                }
            }
            _commitGuard = true;
            _editing = false;
            _edit.Visible = false;
            string text = _edit.Text;
            _wb.Current.SetRaw(_editRow, _editCol, text);
            _activeRow = _editRow;
            _activeCol = _editCol;
            _anchorRow = _editRow;
            _anchorCol = _editCol;
            MarkEdited();
            if (moveDown) SetActiveCell(_activeRow + 1, _activeCol, false);
            _commitGuard = false;
            Focus();
        }

        private void CancelEdit()
        {
            _editing = false;
            _edit.Visible = false;
            Focus();
            Invalidate();
        }

        private void EndEditSilently()
        {
            _editing = false;
            _edit.Visible = false;
        }

        // ---------------- 交互 ----------------

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            if (e.Button != MouseButtons.Left) return;

            int y = Height - TabH;
            if (e.Y >= y)
            {
                int x = 12;
                for (int i = 0; i < _wb.Sheets.Count; i++)
                {
                    int w = Math.Max(72, Theme.Measure(CreateGraphics(), _wb.Sheets[i].Name, Theme.F(8.5f)) + 34);
                    if (e.X >= x && e.X <= x + w)
                    {
                        _wb.Active = i;
                        _calc.Clear();
                        _activeChart = null;
                        _activePivot = null;
                        _activeRow = 0; _activeCol = 0; _anchorRow = 0; _anchorCol = 0;
                        _scrollX = 0; _scrollY = 0;
                        Invalidate();
                        RaiseState();
                        return;
                    }
                    x += w + 4;
                }
                if (e.X >= x + 2 && e.X <= x + 24) AddSheet();
                return;
            }

            if (MaxScrollY > 0 && e.X >= Width - 10)
            {
                _dragV = true;
                DragV(e.Y);
                return;
            }
            if (MaxScrollX > 0 && e.Y >= Height - TabH - 10 && e.Y < Height - TabH)
            {
                _dragH = true;
                DragH(e.X);
                return;
            }

            if (e.Y < FormulaH) return;

            if (e.Y < FormulaH + HeaderH)
            {
                if (e.X > HeaderW)
                {
                    int col = HitCol(e.X);
                    _anchorCol = col;
                    _activeCol = col;
                    _anchorRow = 0;
                    _activeRow = _maxRows - 1;
                    Invalidate();
                    RaiseState();
                }
                return;
            }

            if (e.X < HeaderW)
            {
                int row = HitRow(e.Y);
                _anchorRow = row;
                _activeRow = row;
                _anchorCol = 0;
                _activeCol = _maxCols - 1;
                Invalidate();
                RaiseState();
                return;
            }

            if (e.Y >= FormulaH + HeaderH && _wb.Current.Pivots.Count > 0 && HitPivot(e.X, e.Y))
            {
                var pr = PivotScreenRect(_activePivot);
                _pivotDown = e.Location;
                _pivotOrigRect = pr;
                _pivotOrigW = _activePivot.Width;
                _pivotOrigH = _activePivot.Height;
                _pivotChanged = false;
                _pivotResize = e.X >= pr.Right - 16 && e.Y >= pr.Bottom - 16;
                _pivotMove = !_pivotResize;
                return;
            }

            if (e.Y >= FormulaH + HeaderH && _wb.Current.Charts.Count > 0 && HitChart(e.X, e.Y))
            {
                var cr = ChartScreenRect(_activeChart);
                _chartDown = e.Location;
                _chartOrigRect = cr;
                _chartOrigW = _activeChart.Width;
                _chartOrigH = _activeChart.Height;
                _chartChanged = false;
                _chartResize = e.X >= cr.Right - 16 && e.Y >= cr.Bottom - 16;
                _chartMove = !_chartResize;
                return;
            }

            int rr = HitRow(e.Y);
            int cc = HitCol(e.X);
            if (e.Clicks >= 2)
            {
                var m = _wb.Current.MergeAt(rr, cc);
                if (m != null) { rr = m.R1; cc = m.C1; }
                BeginEdit(rr, cc, null, true);
                return;
            }
            SetActiveCell(rr, cc, (ModifierKeys & Keys.Shift) == Keys.Shift);
            _dragSel = true;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragV) { DragV(e.Y); return; }
            if (_dragH) { DragH(e.X); return; }
            if ((_pivotMove || _pivotResize) && _activePivot != null && (e.Button & MouseButtons.Left) == MouseButtons.Left)
            {
                if (!_pivotChanged)
                {
                    RecordUndo(true);
                    _pivotChanged = true;
                }
                if (_pivotMove)
                {
                    int prX = _pivotOrigRect.X + (e.X - _pivotDown.X);
                    int prY = _pivotOrigRect.Y + (e.Y - _pivotDown.Y);
                    _activePivot.AnchorCol = Math.Max(0, HitCol(prX));
                    _activePivot.AnchorRow = Math.Max(0, Math.Min(_maxRows - 1, HitRow(prY)));
                }
                else
                {
                    _activePivot.Width = Math.Max(260, _pivotOrigW + (int)((e.X - _pivotDown.X) / Math.Max(0.1, _sheetZoom)));
                    _activePivot.Height = Math.Max(180, _pivotOrigH + (int)((e.Y - _pivotDown.Y) / Math.Max(0.1, _sheetZoom)));
                }
                MarkEdited();
                Invalidate();
                RaiseState();
                return;
            }
            if ((_chartMove || _chartResize) && _activeChart != null && (e.Button & MouseButtons.Left) == MouseButtons.Left)
            {
                if (!_chartChanged)
                {
                    RecordUndo(true);
                    _chartChanged = true;
                }
                if (_chartMove)
                {
                    int crX = _chartOrigRect.X + (e.X - _chartDown.X);
                    int crY = _chartOrigRect.Y + (e.Y - _chartDown.Y);
                    _activeChart.AnchorCol = Math.Max(0, HitCol(crX));
                    _activeChart.AnchorRow = Math.Max(0, Math.Min(_maxRows - 1, HitRow(crY)));
                }
                else
                {
                    _activeChart.Width = Math.Max(220, _chartOrigW + (int)((e.X - _chartDown.X) / Math.Max(0.1, _sheetZoom)));
                    _activeChart.Height = Math.Max(150, _chartOrigH + (int)((e.Y - _chartDown.Y) / Math.Max(0.1, _sheetZoom)));
                }
                MarkEdited();
                Invalidate();
                RaiseState();
                return;
            }            if (_dragSel && (e.Button & MouseButtons.Left) == MouseButtons.Left)
            {
                int rr = HitRow(e.Y);
                int cc = HitCol(e.X);
                if (rr != _activeRow || cc != _activeCol)
                {
                    _activeRow = rr;
                    _activeCol = cc;
                    Invalidate();
                    RaiseState();
                }
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _dragSel = false;
            _dragV = false;
            _dragH = false;
            _chartMove = false;
            _chartResize = false;
            _chartChanged = false;
            _pivotMove = false;
            _pivotResize = false;
            _pivotChanged = false;
        }

        private void DragV(int y)
        {
            int top = FormulaH + HeaderH;
            int trackH = Math.Max(20, Height - top - TabH - 10);
            if (MaxScrollY <= 0) return;
            float f = (float)(y - top) / trackH;
            _scrollY = (int)(MaxScrollY * Math.Max(0, Math.Min(1, f)));
            Invalidate();
        }

        private void DragH(int x)
        {
            if (MaxScrollX <= 0) return;
            float f = (float)(x - HeaderW) / Math.Max(20, Width - HeaderW - 12);
            _scrollX = (int)(MaxScrollX * Math.Max(0, Math.Min(1, f)));
            Invalidate();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if ((ModifierKeys & Keys.Shift) == Keys.Shift)
            {
                _scrollX -= e.Delta;
            }
            else
            {
                _scrollY -= e.Delta;
            }
            ClampScroll();
            Invalidate();
        }

        protected override bool IsInputKey(Keys keyData)
        {
            Keys k = keyData & Keys.KeyCode;
            if (k == Keys.Left || k == Keys.Right || k == Keys.Up || k == Keys.Down ||
                k == Keys.Home || k == Keys.End || k == Keys.PageUp || k == Keys.PageDown ||
                k == Keys.Delete || k == Keys.Tab || k == Keys.Enter || k == Keys.F2) return true;
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            bool ctrl = e.Control, shift = e.Shift;
            if (ctrl)
            {
                switch (e.KeyCode)
                {
                    case Keys.C: CopySelection(false); e.SuppressKeyPress = true; return;
                    case Keys.X: CopySelection(true); e.SuppressKeyPress = true; return;
                    case Keys.V: PasteClipboard(); e.SuppressKeyPress = true; return;
                    case Keys.Z: Undo(); e.SuppressKeyPress = true; return;
                    case Keys.Y: Redo(); e.SuppressKeyPress = true; return;
                    case Keys.B: ToggleBold(); e.SuppressKeyPress = true; return;
                    case Keys.I: ToggleItalic(); e.SuppressKeyPress = true; return;
                    case Keys.A:
                        _anchorRow = 0; _anchorCol = 0;
                        _activeRow = Math.Max(0, _wb.Current.UsedRows);
                        _activeCol = Math.Max(0, _wb.Current.UsedCols);
                        Invalidate(); RaiseState(); e.SuppressKeyPress = true; return;
                    case Keys.Home: SetActiveCell(0, 0, shift); e.SuppressKeyPress = true; return;
                }
            }

            switch (e.KeyCode)
            {
                case Keys.Left: SetActiveCell(_activeRow, _activeCol - 1, shift); e.SuppressKeyPress = true; break;
                case Keys.Right: SetActiveCell(_activeRow, _activeCol + 1, shift); e.SuppressKeyPress = true; break;
                case Keys.Up: SetActiveCell(_activeRow - 1, _activeCol, shift); e.SuppressKeyPress = true; break;
                case Keys.Down: SetActiveCell(_activeRow + 1, _activeCol, shift); e.SuppressKeyPress = true; break;
                case Keys.Tab:
                    SetActiveCell(_activeRow, shift ? _activeCol - 1 : _activeCol + 1, false); e.SuppressKeyPress = true; break;
                case Keys.Enter:
                    SetActiveCell(shift ? _activeRow - 1 : _activeRow + 1, _activeCol, false); e.SuppressKeyPress = true; break;
                case Keys.Home: SetActiveCell(_activeRow, 0, shift); e.SuppressKeyPress = true; break;
                case Keys.End: SetActiveCell(_activeRow, Math.Max(0, _wb.Current.UsedCols), shift); e.SuppressKeyPress = true; break;
                case Keys.PageUp: _scrollY -= ViewH; ClampScroll(); Invalidate(); e.SuppressKeyPress = true; break;
                case Keys.PageDown: _scrollY += ViewH; ClampScroll(); Invalidate(); e.SuppressKeyPress = true; break;
                case Keys.Delete: ClearSelection(); e.SuppressKeyPress = true; break;
                case Keys.F2: BeginEdit(_activeRow, _activeCol, null, false); e.SuppressKeyPress = true; break;
            }
        }

        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);
            if (!_editing && e.KeyChar >= ' ' && e.KeyChar != 127)
            {
                BeginEdit(_activeRow, _activeCol, e.KeyChar.ToString(), false);
                e.Handled = true;
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            ClampScroll();
        }

        // ---------------- 单元格操作 ----------------

        private void SelectionRange(out int r1, out int c1, out int r2, out int c2)
        {
            r1 = Math.Min(_anchorRow, _activeRow);
            r2 = Math.Max(_anchorRow, _activeRow);
            c1 = Math.Min(_anchorCol, _activeCol);
            c2 = Math.Max(_anchorCol, _activeCol);
        }

        private void ClearSelection()
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.SetRaw(r, c, "");
            MarkEdited();
        }

        private void CopySelection(bool cut)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            var sb = new StringBuilder();
            for (int r = r1; r <= r2; r++)
            {
                for (int c = c1; c <= c2; c++)
                {
                    if (c > c1) sb.Append('\t');
                    sb.Append(_calc.Display(_wb.Current, r, c));
                }
                sb.Append("\r\n");
            }
            try { Clipboard.SetText(sb.ToString()); } catch { }
            if (cut) ClearSelection();
        }

        private void PasteClipboard()
        {
            string text = null;
            try { if (Clipboard.ContainsText()) text = Clipboard.GetText(); } catch { }
            if (string.IsNullOrEmpty(text)) return;
            RecordUndo(true);
            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            int maxCols = _maxCols;
            for (int i = 0; i < lines.Length; i++)
            {
                if (lines[i].Length == 0 && i == lines.Length - 1) continue;
                string[] parts = lines[i].Split('\t');
                for (int j = 0; j < parts.Length; j++)
                {
                    int r = _activeRow + i;
                    int c = _activeCol + j;
                    if (r >= _maxRows) { _maxRows = r + 10; BuildMetrics(); }
                    if (c >= maxCols) { _maxCols = c + 3; BuildMetrics(); }
                    _wb.Current.SetRaw(r, c, parts[j]);
                }
            }
            MarkEdited();
            _anchorRow = _activeRow;
            _anchorCol = _activeCol;
        }

        public void ToggleBold()
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            bool cur = _wb.Current.StyleAt(r1, c1, true).Bold;
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Bold = !cur;
            MarkEdited();
        }

        public void ToggleItalic()
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            bool cur = _wb.Current.StyleAt(r1, c1, true).Italic;
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Italic = !cur;
            MarkEdited();
        }

        private static readonly Color?[] FillPalette =
        {
            Color.FromArgb(231, 250, 244), Color.FromArgb(255, 243, 214),
            Color.FromArgb(232, 239, 255), Color.FromArgb(241, 243, 246), null
        };

        public void CycleFill()
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            int idx = 0;
            Color? cur = _wb.Current.StyleAt(r1, c1, true).Bg;
            for (int i = 0; i < FillPalette.Length; i++)
                if (FillPalette[i].HasValue == cur.HasValue && (!cur.HasValue || FillPalette[i].Value == cur.Value)) { idx = i; break; }
            idx = (idx + 1) % FillPalette.Length;
            RecordUndo(true);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Bg = FillPalette[idx];
            MarkEdited();
        }

        private static readonly Color[] TextPalette =
        {
            Color.FromArgb(24, 26, 30), Color.FromArgb(196, 64, 64), Color.FromArgb(38, 106, 214),
            Color.FromArgb(0, 140, 104), Color.White
        };

        private int _textColorIdx;

        public void CycleTextColor()
        {
            _textColorIdx = (_textColorIdx + 1) % TextPalette.Length;
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Fg = TextPalette[_textColorIdx];
            MarkEdited();
        }

        public void SetAlign(CellAlign align)
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Align = align;
            MarkEdited();
        }

        // ---------------- Office 常用能力 ----------------

        public bool CurrentBold
        {
            get
            {
                var st = _wb.Current.StyleAt(_activeRow, _activeCol, false);
                return st != null && st.Bold;
            }
        }

        public bool CurrentItalic
        {
            get
            {
                var st = _wb.Current.StyleAt(_activeRow, _activeCol, false);
                return st != null && st.Italic;
            }
        }

        public void SetTextColor(Color color)
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Fg = color;
            MarkEdited();
        }

        public void SetFillColor(Color? color)
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).Bg = color;
            MarkEdited();
        }

        public int CurrentNumberFormat
        {
            get
            {
                var st = _wb.Current.StyleAt(_activeRow, _activeCol, false);
                return st == null ? 0 : st.NumFmt;
            }
        }

        public void CycleNumberFormat()
        {
            RecordUndo(true);
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            int next = (_wb.Current.StyleAt(_activeRow, _activeCol, true).NumFmt + 1) % 5;
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    _wb.Current.StyleAt(r, c, true).NumFmt = next;
            MarkEdited();
        }

        public string NumberFormatName
        {
            get
            {
                string[] names = { "常规", "数值", "百分比", "货币", "日期" };
                int i = Math.Max(0, Math.Min(names.Length - 1, CurrentNumberFormat));
                return Lang.S(names[i]);
            }
        }

        public void Copy() { CopySelection(false); }
        public void Cut() { CopySelection(true); }
        public void PasteFromClipboard() { PasteClipboard(); }

        public void SelectAllCells()
        {
            _anchorRow = 0;
            _anchorCol = 0;
            _activeRow = Math.Min(Math.Max(0, _maxRows - 1), Math.Max(1, _wb.Current.UsedRows));
            _activeCol = Math.Min(Math.Max(0, _maxCols - 1), Math.Max(0, _wb.Current.UsedCols));
            Invalidate();
            RaiseState();
        }

        private int UsedRowsForSelection() { return Math.Max(0, _wb.Current.UsedRows); }
        private int UsedColsForSelection() { return Math.Max(0, _wb.Current.UsedCols); }

        public bool SortSelection(bool ascending)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            if (r1 == r2 && c1 == c2)
            {
                r1 = 0; c1 = 0;
                r2 = Math.Max(1, _wb.Current.UsedRows);
                c2 = Math.Max(0, _wb.Current.UsedCols);
                while (c2 > c1 && ColumnHasFormula(r1, r2, c2)) c2--;
            }
            if (r2 <= r1 || c2 < c1) return false;
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                {
                    var cell = _wb.Current.Peek(r, c);
                    if (cell != null && !string.IsNullOrEmpty(cell.Raw) && cell.Raw[0] == '=') return false;
                }
            foreach (var m in _wb.Current.Merges)
                if (!(m.R2 < r1 || m.R1 > r2 || m.C2 < c1 || m.C1 > c2)) return false;

            var keyCol = (_activeCol >= c1 && _activeCol <= c2) ? _activeCol : c1;
            var list = new List<KeyValuePair<string, Cell[]>>();
            for (int r = r1; r <= r2; r++)
            {
                var cells = new Cell[c2 - c1 + 1];
                for (int c = c1; c <= c2; c++)
                {
                    var cell = _wb.Current.Peek(r, c);
                    cells[c - c1] = cell == null ? null : cell.Clone();
                }
                object value = _calc.EvalCell(_wb.Current, r, keyCol);
                list.Add(new KeyValuePair<string, Cell[]>(SortKey(value, r, keyCol), cells));
            }

            RecordUndo(true);
            list.Sort(delegate(KeyValuePair<string, Cell[]> a, KeyValuePair<string, Cell[]> b)
            {
                int cmp = string.Compare(a.Key, b.Key, StringComparison.CurrentCultureIgnoreCase);
                return ascending ? cmp : -cmp;
            });

            for (int i = 0; i < list.Count; i++)
            {
                int r = r1 + i;
                Dictionary<int, Cell> row;
                if (!_wb.Current.Rows.TryGetValue(r, out row))
                {
                    row = new Dictionary<int, Cell>();
                    _wb.Current.Rows[r] = row;
                }
                for (int c = c1; c <= c2; c++) row.Remove(c);
                var cells = list[i].Value;
                for (int j = 0; j < cells.Length; j++)
                    if (cells[j] != null) row[c1 + j] = cells[j];
                if (row.Count == 0) _wb.Current.Rows.Remove(r);
            }
            _calc.Clear();
            MarkEdited();
            return true;
        }

        private bool ColumnHasFormula(int r1, int r2, int col)
        {
            for (int r = r1; r <= r2; r++)
            {
                var cell = _wb.Current.Peek(r, col);
                if (cell != null && !string.IsNullOrEmpty(cell.Raw) && cell.Raw[0] == '=') return true;
            }
            return false;
        }

        private string SortKey(object value, int row, int keyCol)
        {
            double d;
            if (value is double) return "0" + ((double)value).ToString("0000000000000000.000000", CultureInfo.InvariantCulture);
            if (value is int || value is long || value is decimal)
            {
                d = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                return "0" + d.ToString("0000000000000000.000000", CultureInfo.InvariantCulture);
            }
            string s = _calc.Display(_wb.Current, row, keyCol);
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, out d))
                return "0" + d.ToString("0000000000000000.000000", CultureInfo.InvariantCulture);
            return "1" + s;
        }

        public bool FindNext(string text, bool matchCase)
        {
            if (string.IsNullOrEmpty(text)) return false;
            int rows = Math.Max(1, _wb.Current.UsedRows + 1);
            int cols = Math.Max(1, _wb.Current.UsedCols + 1);
            int start = _activeRow * cols + _activeCol + 1;
            int total = rows * cols;
            for (int k = 0; k < total; k++)
            {
                int pos = (start + k) % total;
                int r = pos / cols, c = pos % cols;
                string raw = _wb.Current.Peek(r, c) == null ? "" : _wb.Current.Peek(r, c).Raw;
                string shown = _calc.Display(_wb.Current, r, c);
                if (Contains(raw, text, matchCase) || Contains(shown, text, matchCase))
                {
                    SetActiveCell(r, c, false);
                    Invalidate();
                    RaiseState();
                    return true;
                }
            }
            return false;
        }

        private static bool Contains(string source, string text, bool matchCase)
        {
            if (string.IsNullOrEmpty(source)) return false;
            return source.IndexOf(text, matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public bool ReplaceCurrent(string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(find)) return false;
            var cell = _wb.Current.Peek(_activeRow, _activeCol);
            if (cell == null || !Contains(cell.Raw, find, matchCase))
            {
                if (!FindNext(find, matchCase)) return false;
                cell = _wb.Current.Peek(_activeRow, _activeCol);
                if (cell == null || !Contains(cell.Raw, find, matchCase)) return false;
            }
            RecordUndo(true);
            cell.Raw = ReplaceText(cell.Raw, find, replacement, matchCase);
            _calc.Clear();
            MarkEdited();
            return true;
        }

        public int ReplaceAll(string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(find)) return 0;
            int count = 0;
            RecordUndo(true);
            foreach (var row in _wb.Current.Rows.Values)
            {
                foreach (var cell in row.Values)
                {
                    if (Contains(cell.Raw, find, matchCase))
                    {
                        cell.Raw = ReplaceText(cell.Raw, find, replacement, matchCase);
                        count++;
                    }
                }
            }
            if (count > 0)
            {
                _calc.Clear();
                MarkEdited();
            }
            return count;
        }

        private static string ReplaceText(string source, string find, string replacement, bool matchCase)
        {
            if (string.IsNullOrEmpty(source)) return source;
            var cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            var sb = new StringBuilder();
            int from = 0;
            while (from < source.Length)
            {
                int idx = source.IndexOf(find, from, cmp);
                if (idx < 0) { sb.Append(source, from, source.Length - from); break; }
                sb.Append(source, from, idx - from);
                sb.Append(replacement ?? "");
                from = idx + find.Length;
            }
            return sb.ToString();
        }

        public void AutoFitSelectedColumns()
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            using (var g = CreateGraphics())
            {
                Font font = UiScale.UiFont(9.5f);
                Font bold = UiScale.UiFont(9.5f, FontStyle.Bold);
                for (int c = c1; c <= c2; c++)
                {
                    int width = 64;
                    for (int r = r1; r <= r2; r++)
                    {
                        string s = _calc.Display(_wb.Current, r, c);
                        var st = _wb.Current.StyleAt(r, c, false);
                        var f = st != null && st.Bold ? bold : font;
                        int w = (int)Math.Ceiling(g.MeasureString(s, f).Width) + 18;
                        if (w > width) width = w;
                    }
                    _colWidths[c] = Math.Max(40, Math.Min(420, width));
                }
            }
            BuildMetrics();
            Invalidate();
            RaiseState();
        }

        public bool AddWorksheet()
        {
            AddSheet();
            return true;
        }

        public bool SetValidationOnSelection(string options)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            var list = new List<string>();
            if (!string.IsNullOrEmpty(options))
            {
                foreach (string raw in options.Replace('，', ',').Split(','))
                {
                    string s = raw.Trim();
                    if (s.Length == 0) continue;
                    bool dup = false;
                    foreach (string e in list) if (string.Equals(e, s, StringComparison.OrdinalIgnoreCase)) { dup = true; break; }
                    if (!dup) list.Add(s);
                    if (list.Count >= 30) break;
                }
            }
            RecordUndo(true);
            for (int i = _wb.Current.Validations.Count - 1; i >= 0; i--)
            {
                var v = _wb.Current.Validations[i];
                bool overlap = !(v.R2 < r1 || v.R1 > r2 || v.C2 < c1 || v.C1 > c2);
                if (overlap) _wb.Current.Validations.RemoveAt(i);
            }
            if (list.Count > 0)
            {
                _wb.Current.Validations.Add(new SheetValidation
                {
                    R1 = r1, C1 = c1, R2 = r2, C2 = c2, Kind = ValidationKind.List, Options = list
                });
            }
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool SetValidationOnSelection(ValidationKind kind, ValidationOp op, string value1, string value2, string options)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            var list = new List<string>();
            if (!string.IsNullOrEmpty(options))
                foreach (string raw in options.Replace('，', ',').Split(','))
                {
                    string s = raw.Trim();
                    if (s.Length == 0 || list.Contains(s)) continue;
                    list.Add(s);
                    if (list.Count >= 30) break;
                }
            RecordUndo(true);
            for (int i = _wb.Current.Validations.Count - 1; i >= 0; i--)
            {
                var v = _wb.Current.Validations[i];
                bool overlap = !(v.R2 < r1 || v.R1 > r2 || v.C2 < c1 || v.C1 > c2);
                if (overlap) _wb.Current.Validations.RemoveAt(i);
            }
            bool empty = kind == ValidationKind.List ? list.Count == 0 : string.IsNullOrWhiteSpace(value1);
            if (!empty)
            {
                _wb.Current.Validations.Add(new SheetValidation
                {
                    R1 = r1, C1 = c1, R2 = r2, C2 = c2,
                    Kind = kind, Op = op, Value1 = value1.Trim(), Value2 = (value2 ?? "").Trim(),
                    Options = list
                });
            }
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool ClearValidationOnSelection()
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            int removed = 0;
            for (int i = _wb.Current.Validations.Count - 1; i >= 0; i--)
            {
                var v = _wb.Current.Validations[i];
                bool overlap = !(v.R2 < r1 || v.R1 > r2 || v.C2 < c1 || v.C1 > c2);
                if (overlap) { _wb.Current.Validations.RemoveAt(i); removed++; }
            }
            if (removed > 0)
            {
                MarkEdited();
                Invalidate();
                RaiseState();
            }
            return removed > 0;
        }

        public string ActiveValidationOptions
        {
            get
            {
                var v = _wb.Current.ValidationAt(_activeRow, _activeCol);
                return v == null ? "" : string.Join(", ", v.Options.ToArray());
            }
        }

        public SheetValidation ActiveValidation
        {
            get { return _wb.Current.ValidationAt(_activeRow, _activeCol); }
        }

        public string ActiveComment
        {
            get
            {
                var cm = _wb.Current.CommentAt(_activeRow, _activeCol);
                return cm == null ? "" : cm.Text;
            }
        }

        public string ActiveCommentAuthor
        {
            get
            {
                var cm = _wb.Current.CommentAt(_activeRow, _activeCol);
                return cm == null ? "NOVA" : cm.Author;
            }
        }

        public bool SetCommentOnSelection(string text, string author)
        {
            if (string.IsNullOrWhiteSpace(text)) return DeleteCommentOnSelection();
            RecordUndo(true);
            var cm = _wb.Current.CommentAt(_activeRow, _activeCol);
            if (cm == null)
            {
                cm = new SheetComment { R = _activeRow, C = _activeCol };
                _wb.Current.Comments.Add(cm);
            }
            cm.Text = text.Trim();
            cm.Author = string.IsNullOrWhiteSpace(author) ? "NOVA" : author.Trim();
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool DeleteCommentOnSelection()
        {
            var cm = _wb.Current.CommentAt(_activeRow, _activeCol);
            if (cm == null) return false;
            RecordUndo(true);
            _wb.Current.Comments.Remove(cm);
            MarkEdited();
            Invalidate();
            RaiseState();
            return true;
        }

        public bool RenameWorksheet(string name)
        {
            name = (name ?? "").Trim();
            if (name.Length == 0) return false;
            foreach (var sh in _wb.Sheets)
                if (!ReferenceEquals(sh, _wb.Current) && string.Equals(sh.Name, name, StringComparison.OrdinalIgnoreCase))
                    return false;
            RecordUndo(true);
            _wb.Current.Name = name;
            MarkEdited();
            return true;
        }

        public bool DeleteWorksheet()
        {
            if (_wb.Sheets.Count <= 1) return false;
            RecordUndo(true);
            _wb.Sheets.RemoveAt(_wb.Active);
            if (_wb.Active >= _wb.Sheets.Count) _wb.Active = _wb.Sheets.Count - 1;
            _calc.Clear();
            MarkEdited();
            return true;
        }

        public string CurrentSheetName { get { return _wb.Current.Name; } }
        public int WorksheetCount { get { return _wb.Sheets.Count; } }

        public string SelectionRef
        {
            get
            {
                int r1, c1, r2, c2;
                SelectionRange(out r1, out c1, out r2, out c2);
                string a = SheetUtil.ColumnName(c1) + (r1 + 1);
                string b = SheetUtil.ColumnName(c2) + (r2 + 1);
                return a == b ? a : a + ":" + b;
            }
        }

        public void SetConditionalOnSelection(CondFmtKind kind, double value1, double value2, string text, Color color)
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            RecordUndo(true);
            for (int i = _wb.Current.Conditionals.Count - 1; i >= 0; i--)
            {
                var c = _wb.Current.Conditionals[i];
                if (!(c.R2 < r1 || c.R1 > r2 || c.C2 < c1 || c.C1 > c2))
                    _wb.Current.Conditionals.RemoveAt(i);
            }
            _wb.Current.Conditionals.Add(new SheetConditional
            {
                Kind = kind, R1 = r1, C1 = c1, R2 = r2, C2 = c2,
                Value1 = value1, Value2 = value2, Text = text ?? "", Color = color
            });
            MarkEdited();
        }

        public void ClearConditionalOnSelection()
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            bool changed = false;
            for (int i = _wb.Current.Conditionals.Count - 1; i >= 0; i--)
            {
                var c = _wb.Current.Conditionals[i];
                if (!(c.R2 < r1 || c.R1 > r2 || c.C2 < c1 || c.C1 > c2))
                {
                    _wb.Current.Conditionals.RemoveAt(i);
                    changed = true;
                }
            }
            if (changed)
            {
                RecordUndo(true);
                MarkEdited();
            }
        }

        public string ConditionalSummary
        {
            get
            {
                if (_wb.Current.Conditionals.Count == 0) return "无";
                var parts = new List<string>();
                foreach (var c in _wb.Current.Conditionals)
                {
                    parts.Add(c.Ref + " " + c.Description);
                    if (parts.Count >= 3) break;
                }
                string text = string.Join("；", parts.ToArray());
                if (_wb.Current.Conditionals.Count > 3) text += "…";
                return text;
            }
        }

        private Dictionary<SheetConditional, double[]> BuildConditionRanges(SheetModel sheet)
        {
            var map = new Dictionary<SheetConditional, double[]>();
            foreach (var c in sheet.Conditionals)
            {
                double min = double.MaxValue, max = double.MinValue;
                for (int r = c.R1; r <= c.R2; r++)
                {
                    for (int col = c.C1; col <= c.C2; col++)
                    {
                        var n = _calc.TryNumber(_calc.EvalCell(sheet, r, col));
                        if (n.HasValue)
                        {
                            min = Math.Min(min, n.Value);
                            max = Math.Max(max, n.Value);
                        }
                    }
                }
                map[c] = new double[] { min == double.MaxValue ? 0 : min, max == double.MinValue ? 0 : max };
            }
            return map;
        }

        private Color ConditionalBg(SheetModel sheet, int r, int c, Dictionary<SheetConditional, double[]> ranges, out float bar)
        {
            bar = 0;
            Color result = Color.Transparent;
            if (sheet.Conditionals.Count == 0) return result;
            var raw = sheet.Peek(r, c);
            string text = raw == null ? "" : raw.Raw;
            string display = _calc.Display(sheet, r, c);
            double? number = _calc.TryNumber(sheet.Peek(r, c) == null ? null : _calc.EvalCell(sheet, r, c));
            foreach (var rule in sheet.Conditionals)
            {
                if (!rule.Contains(r, c)) continue;
                bool hit = false;
                switch (rule.Kind)
                {
                    case CondFmtKind.Greater: hit = number.HasValue && number.Value > rule.Value1; break;
                    case CondFmtKind.Less: hit = number.HasValue && number.Value < rule.Value1; break;
                    case CondFmtKind.Between:
                        hit = number.HasValue && number.Value >= Math.Min(rule.Value1, rule.Value2) && number.Value <= Math.Max(rule.Value1, rule.Value2); break;
                    case CondFmtKind.Equal: hit = number.HasValue && Math.Abs(number.Value - rule.Value1) < 0.000001; break;
                    case CondFmtKind.ContainsText: hit = !string.IsNullOrEmpty(rule.Text) && (display.IndexOf(rule.Text, StringComparison.OrdinalIgnoreCase) >= 0 || text.IndexOf(rule.Text, StringComparison.OrdinalIgnoreCase) >= 0); break;
                    case CondFmtKind.Duplicate:
                        if (!string.IsNullOrEmpty(text))
                        {
                            int same = 0;
                            for (int rr = rule.R1; rr <= rule.R2; rr++)
                                for (int cc = rule.C1; cc <= rule.C2; cc++)
                                {
                                    var other = sheet.Peek(rr, cc);
                                    if (other != null && !string.IsNullOrEmpty(other.Raw) && string.Equals(other.Raw, text, StringComparison.OrdinalIgnoreCase)) same++;
                                }
                            hit = same > 1;
                        }
                        break;
                    case CondFmtKind.ColorScale:
                        if (number.HasValue)
                        {
                            var range = ranges[rule];
                            float t = range[1] - range[0] < 0.000001 ? 0.5f : (float)((number.Value - range[0]) / (range[1] - range[0]));
                            result = ColorScaleColor(Math.Max(0f, Math.Min(1f, t)));
                            continue;
                        }
                        break;
                    case CondFmtKind.DataBar:
                        if (number.HasValue)
                        {
                            var range = ranges[rule];
                            float t = range[1] - range[0] < 0.000001 ? 1f : (float)((number.Value - range[0]) / (range[1] - range[0]));
                            bar = Math.Max(0.03f, Math.Min(1f, t));
                            result = Color.Transparent;
                            continue;
                        }
                        break;
                }
                if (hit) result = rule.Color;
            }
            return result;
        }

        private static Color ColorScaleColor(float t)
        {
            Color low = Color.FromArgb(255, 248, 105, 107);
            Color mid = Color.FromArgb(255, 255, 235, 132);
            Color high = Color.FromArgb(255, 99, 190, 123);
            if (t <= 0.5f) return Blend(low, mid, t * 2f);
            return Blend(mid, high, (t - 0.5f) * 2f);
        }

        private static Color Blend(Color a, Color b, float t)
        {
            t = Math.Max(0f, Math.Min(1f, t));
            return Color.FromArgb(
                (int)(a.A + (b.A - a.A) * t),
                (int)(a.R + (b.R - a.R) * t),
                (int)(a.G + (b.G - a.G) * t),
                (int)(a.B + (b.B - a.B) * t));
        }

        public void SumSelection()
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            if (r1 == r2 && c1 == c2)
            {
                if (_activeRow == 0) return;
                c1 = c2 = _activeCol;
                r1 = 0;
                r2 = _activeRow - 1;
            }
            string range = SheetUtil.ColumnName(c1) + (r1 + 1) + ":" + SheetUtil.ColumnName(c2) + (r2 + 1);
            RecordUndo(true);
            _wb.Current.SetRaw(r2 + 1, c1, "=SUM(" + range + ")");
            MarkEdited();
            SetActiveCell(r2 + 1, c1, false);
        }

        public void AverageSelection()
        {
            int r1, c1, r2, c2;
            SelectionRange(out r1, out c1, out r2, out c2);
            if (r1 == r2 && c1 == c2)
            {
                if (_activeRow == 0) return;
                c1 = c2 = _activeCol;
                r1 = 0;
                r2 = _activeRow - 1;
            }
            string range = SheetUtil.ColumnName(c1) + (r1 + 1) + ":" + SheetUtil.ColumnName(c2) + (r2 + 1);
            RecordUndo(true);
            _wb.Current.SetRaw(r2 + 1, c1, "=AVERAGE(" + range + ")");
            MarkEdited();
            SetActiveCell(r2 + 1, c1, false);
        }

        public void InsertRow()
        {
            RecordUndo(true);
            _wb.Current.InsertRow(_activeRow);
            MarkEdited();
        }

        public void DeleteRow()
        {
            RecordUndo(true);
            _wb.Current.DeleteRow(_activeRow);
            MarkEdited();
        }

        public void InsertCol()
        {
            RecordUndo(true);
            _wb.Current.InsertCol(_activeCol);
            MarkEdited();
        }

        public void DeleteCol()
        {
            RecordUndo(true);
            _wb.Current.DeleteCol(_activeCol);
            MarkEdited();
        }

        private void AddSheet()
        {
            RecordUndo(true);
            var sh = new SheetModel { Name = "Sheet" + (_wb.Sheets.Count + 1) };
            _wb.Sheets.Add(sh);
            _wb.Active = _wb.Sheets.Count - 1;
            _calc.Clear();
            MarkEdited();
        }
    }
}






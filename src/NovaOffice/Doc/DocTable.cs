using System;
using System.Collections.Generic;

namespace NovaOffice.Doc
{
    /// <summary>文字文档表格：纯自研结构，支持行列增删与单元格文本。</summary>
    public class DTable
    {
        public const float RowH = 34f;
        public const float HeaderRowH = 36f;
        public const float CellPad = 8f;
        public const float BorderW = 1f;

        public int Rows;
        public int Cols;
        private readonly List<string> _cells;

        public DTable(int rows, int cols)
        {
            Rows = Math.Max(1, rows);
            Cols = Math.Max(1, cols);
            _cells = new List<string>(Rows * Cols);
            for (int i = 0; i < Rows * Cols; i++) _cells.Add("");
        }

        public string Get(int r, int c)
        {
            if (r < 0 || r >= Rows || c < 0 || c >= Cols) return "";
            return _cells[r * Cols + c] ?? "";
        }

        public void Set(int r, int c, string text)
        {
            if (r < 0 || r >= Rows || c < 0 || c >= Cols) return;
            _cells[r * Cols + c] = text ?? "";
        }

        public float Height
        {
            get { return Rows <= 0 ? 0 : HeaderRowH + (Rows - 1) * RowH; }
        }

        public float RowHeight(int row)
        {
            return row == 0 ? HeaderRowH : RowH;
        }

        public float RowTop(int row)
        {
            float y = 0;
            for (int i = 0; i < row; i++) y += RowHeight(i);
            return y;
        }

        public float ColLeft(int col, float totalWidth)
        {
            return totalWidth * col / Cols;
        }

        public float ColWidth(float totalWidth)
        {
            return totalWidth / Cols;
        }

        public void InsertRow(int at)
        {
            at = Math.Max(1, Math.Min(Rows, at));
            for (int c = 0; c < Cols; c++) _cells.Insert(at * Cols + c, "");
            Rows++;
        }

        public void DeleteRow(int at)
        {
            if (Rows <= 1 || at < 1 || at >= Rows) return;
            _cells.RemoveRange(at * Cols, Cols);
            Rows--;
        }

        public void InsertCol(int at)
        {
            at = Math.Max(0, Math.Min(Cols, at));
            for (int r = Rows - 1; r >= 0; r--) _cells.Insert(r * Cols + at, "");
            Cols++;
        }

        public void DeleteCol(int at)
        {
            if (Cols <= 1 || at < 0 || at >= Cols) return;
            for (int r = Rows - 1; r >= 0; r--) _cells.RemoveAt(r * Cols + at);
            Cols--;
        }

        public DTable Clone()
        {
            var t = new DTable(Rows, Cols);
            for (int i = 0; i < _cells.Count; i++) t._cells[i] = _cells[i];
            return t;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;

namespace NovaOffice.Sheet
{
    public enum CellAlign { Left, Center, Right }
    public enum CondFmtKind { Greater, Less, Between, Equal, ContainsText, Duplicate, ColorScale, DataBar }

    public class CellStyle
    {
        public bool Bold;
        public bool Italic;
        public Color? Bg;
        public Color? Fg;
        public CellAlign Align = CellAlign.Left;
        public int NumFmt; // 0 常规 1 数值 2 百分比 3 货币 4 日期

        public bool IsDefault
        {
            get { return !Bold && !Italic && Bg == null && Fg == null && Align == CellAlign.Left && NumFmt == 0; }
        }

        public CellStyle Clone()
        {
            return new CellStyle { Bold = Bold, Italic = Italic, Bg = Bg, Fg = Fg, Align = Align, NumFmt = NumFmt };
        }
    }

    public class Cell
    {
        public string Raw = "";
        public CellStyle Style = new CellStyle();

        public Cell Clone()
        {
            return new Cell { Raw = Raw, Style = Style.Clone() };
        }
    }

    public enum SheetChartKind { Column, Bar, Line, Pie, Area }

    public class SheetChart
    {
        public string Title = "销售趋势";
        public SheetChartKind Kind = SheetChartKind.Column;
        public int R1, C1, R2, C2;
        public int AnchorRow, AnchorCol;
        public int Width = 520, Height = 320;
        public bool ShowLegend = true;

        public string RangeRef
        {
            get
            {
                if (R1 == R2 && C1 == C2) return SheetUtil.ColumnName(C1) + (R1 + 1);
                return SheetUtil.ColumnName(C1) + (R1 + 1) + ":" + SheetUtil.ColumnName(C2) + (R2 + 1);
            }
        }

        public string KindName
        {
            get
            {
                switch (Kind)
                {
                    case SheetChartKind.Bar: return "条形图";
                    case SheetChartKind.Line: return "折线图";
                    case SheetChartKind.Pie: return "饼图";
                    case SheetChartKind.Area: return "面积图";
                    default: return "柱形图";
                }
            }
        }
    }

    public enum PivotAgg { Sum, Count, Average, Max, Min }

    /// <summary>自动筛选：区域首行为表头，隐藏列值不在 Allowed 中的数据行。</summary>
    public class SheetFilter
    {
        public int R1, C1, R2, C2;
        public int Column;
        public readonly List<string> Allowed = new List<string>();

        public string Ref
        {
            get { return SheetUtil.ColumnName(C1) + (R1 + 1) + ":" + SheetUtil.ColumnName(C2) + (R2 + 1); }
        }

        public string ColumnName
        {
            get { return SheetUtil.ColumnName(Column); }
        }

        public bool Contains(int r, int c)
        {
            return r >= R1 && r <= R2 && c >= C1 && c <= C2;
        }

        public bool Allows(string raw)
        {
            return Allowed.Contains((raw ?? "").Trim());
        }
    }

    public class SheetPivot
    {        public string Title = "销售透视表";
        public int R1, C1, R2, C2;
        public int RowField = 0;
        public int ColField = -1;
        public int ValueField = -1;
        public PivotAgg Agg = PivotAgg.Sum;
        public int AnchorRow, AnchorCol;
        public int Width = 560, Height = 340;

        public string RangeRef
        {
            get
            {
                if (R1 == R2 && C1 == C2) return SheetUtil.ColumnName(C1) + (R1 + 1);
                return SheetUtil.ColumnName(C1) + (R1 + 1) + ":" + SheetUtil.ColumnName(C2) + (R2 + 1);
            }
        }

        public string AggName
        {
            get
            {
                switch (Agg)
                {
                    case PivotAgg.Count: return "计数";
                    case PivotAgg.Average: return "平均值";
                    case PivotAgg.Max: return "最大值";
                    case PivotAgg.Min: return "最小值";
                    default: return "求和";
                }
            }
        }
    }

    public class SheetComment
    {
        public int R, C;
        public string Text = "";
        public string Author = "NOVA";
    }

    public enum ValidationKind { List, Whole, Decimal, Date, TextLength, Custom }
    public enum ValidationOp { Between, NotBetween, Greater, Less, Equal, NotEqual }

    public class SheetValidation
    {
        public int R1, C1, R2, C2;
        public ValidationKind Kind = ValidationKind.List;
        public ValidationOp Op = ValidationOp.Between;
        public string Value1 = "";
        public string Value2 = "";
        public List<string> Options = new List<string>();

        public bool Contains(int r, int c)
        {
            return r >= R1 && r <= R2 && c >= C1 && c <= C2;
        }

        public string Ref
        {
            get
            {
                if (R1 == R2 && C1 == C2) return SheetUtil.ColumnName(C1) + (R1 + 1);
                return SheetUtil.ColumnName(C1) + (R1 + 1) + ":" + SheetUtil.ColumnName(C2) + (R2 + 1);
            }
        }

        public string Description
        {
            get
            {
                string head;
                switch (Kind)
                {
                    case ValidationKind.Whole: head = "整数"; break;
                    case ValidationKind.Decimal: head = "数值"; break;
                    case ValidationKind.Date: head = "日期"; break;
                    case ValidationKind.TextLength: head = "文本长度"; break;
                    case ValidationKind.Custom: return "自定义公式 " + Value1;
                    default: return "列表：" + string.Join(" / ", Options.ToArray());
                }
                string op;
                switch (Op)
                {
                    case ValidationOp.NotBetween: op = "不介于"; break;
                    case ValidationOp.Greater: op = "大于"; break;
                    case ValidationOp.Less: op = "小于"; break;
                    case ValidationOp.Equal: op = "等于"; break;
                    case ValidationOp.NotEqual: op = "不等于"; break;
                    default: op = "介于"; break;
                }
                if (Op == ValidationOp.Between || Op == ValidationOp.NotBetween) return head + " " + op + " " + Value1 + " 与 " + Value2;
                return head + " " + op + " " + Value1;
            }
        }

        /// <summary>返回空串表示通过，否则为拒绝原因。</summary>
        public string Check(string raw)
        {
            raw = (raw ?? "").Trim();
            if (raw.Length == 0) return "";
            if (Kind == ValidationKind.Custom) return "";
            if (Kind == ValidationKind.List)
            {
                foreach (string option in Options)
                    if (string.Equals(option, raw, StringComparison.OrdinalIgnoreCase)) return "";
                return "该单元格只允许输入：" + string.Join(" / ", Options.ToArray());
            }
            double number;
            if (Kind == ValidationKind.Date && DateTime.TryParse(raw, out var dt))
                number = dt.ToOADate();
            else if (!double.TryParse(raw, NumberStyles.Any, CultureInfo.CurrentCulture, out number))
                return Description + "：请输入有效数字";
            if (Kind == ValidationKind.Whole && Math.Abs(number - Math.Round(number)) > 1e-9)
                return "该单元格只允许整数";
            if (Kind == ValidationKind.TextLength) number = raw.Length;
            double v1 = ParseValue(Value1), v2 = ParseValue(Value2);
            bool ok;
            switch (Op)
            {
                case ValidationOp.NotBetween: ok = number < v1 || number > v2; break;
                case ValidationOp.Greater: ok = number > v1; break;
                case ValidationOp.Less: ok = number < v1; break;
                case ValidationOp.Equal: ok = Math.Abs(number - v1) < 1e-9; break;
                case ValidationOp.NotEqual: ok = Math.Abs(number - v1) >= 1e-9; break;
                default: ok = number >= v1 && number <= v2; break;
            }
            return ok ? "" : Description;
        }

        private static double ParseValue(string s)
        {
            s = (s ?? "").Trim();
            if (DateTime.TryParse(s, out var dt) && !double.TryParse(s, out _)) return dt.ToOADate();
            double.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, out var d);
            return d;
        }
    }

    public class SheetConditional
    {
        public CondFmtKind Kind = CondFmtKind.Greater;
        public int R1, C1, R2, C2;
        public double Value1, Value2;
        public string Text = "";
        public Color Color = Color.FromArgb(255, 199, 206);

        public bool Contains(int r, int c)
        {
            return r >= R1 && r <= R2 && c >= C1 && c <= C2;
        }

        public string Ref
        {
            get
            {
                if (R1 == R2 && C1 == C2) return SheetUtil.ColumnName(C1) + (R1 + 1);
                return SheetUtil.ColumnName(C1) + (R1 + 1) + ":" + SheetUtil.ColumnName(C2) + (R2 + 1);
            }
        }

        public string Description
        {
            get
            {
                switch (Kind)
                {
                    case CondFmtKind.Greater: return "大于 " + Value1;
                    case CondFmtKind.Less: return "小于 " + Value1;
                    case CondFmtKind.Between: return Value1 + " ~ " + Value2;
                    case CondFmtKind.Equal: return "等于 " + Value1;
                    case CondFmtKind.ContainsText: return "包含“" + Text + "”";
                    case CondFmtKind.Duplicate: return "重复值";
                    case CondFmtKind.ColorScale: return "色阶";
                    default: return "数据条";
                }
            }
        }
    }

    public class MergeRange
    {        public int R1, C1, R2, C2;

        public string Ref
        {
            get
            {
                return SheetUtil.ColumnName(C1) + (R1 + 1) + ":" + SheetUtil.ColumnName(C2) + (R2 + 1);
            }
        }

        public bool Contains(int r, int c)
        {
            return r >= R1 && r <= R2 && c >= C1 && c <= C2;
        }

        public bool IsAnchor(int r, int c) { return r == R1 && c == C1; }
    }

    public class SheetModel
    {
        public string Name = "Sheet1";
        public readonly Dictionary<int, Dictionary<int, Cell>> Rows = new Dictionary<int, Dictionary<int, Cell>>();
        public readonly List<MergeRange> Merges = new List<MergeRange>();
        public readonly List<SheetValidation> Validations = new List<SheetValidation>();
        public readonly List<SheetConditional> Conditionals = new List<SheetConditional>();
        public readonly List<SheetComment> Comments = new List<SheetComment>();
        public readonly List<SheetChart> Charts = new List<SheetChart>();
        public readonly List<SheetPivot> Pivots = new List<SheetPivot>();
        public SheetFilter Filter;
        public int FreezeRows;
        public int FreezeCols;

        public SheetConditional ConditionAt(int r, int c)
        {
            foreach (var v in Conditionals) if (v.Contains(r, c)) return v;
            return null;
        }

        public SheetValidation ValidationAt(int r, int c)
        {
            foreach (var v in Validations) if (v.Contains(r, c)) return v;
            return null;
        }

        public SheetComment CommentAt(int r, int c)
        {
            foreach (var cm in Comments) if (cm.R == r && cm.C == c) return cm;
            return null;
        }

        public MergeRange MergeAt(int r, int c)
        {
            foreach (var m in Merges) if (m.Contains(r, c)) return m;
            return null;
        }

        public bool IsAnchor(int r, int c)
        {
            var m = MergeAt(r, c);
            return m != null && m.IsAnchor(r, c);
        }

        public bool IsRowHidden(int r)
        {
            if (Filter == null) return false;
            if (r <= Filter.R1 || r > Filter.R2) return false;
            var cell = Peek(r, Filter.Column);
            return !Filter.Allows(cell == null ? "" : cell.Raw);
        }

        public List<string> UniqueFilterValues()
        {
            var list = new List<string>();
            if (Filter == null) return list;
            for (int r = Filter.R1 + 1; r <= Filter.R2; r++)
            {
                var cell = Peek(r, Filter.Column);
                string v = cell == null ? "" : (cell.Raw ?? "").Trim();
                bool exists = false;
                foreach (string s in list) if (string.Equals(s, v, StringComparison.OrdinalIgnoreCase)) { exists = true; break; }
                if (!exists) list.Add(v);
            }
            return list;
        }

        public int VisibleRowCount
        {
            get
            {
                if (Filter == null) return 0;
                int n = 0;
                for (int r = Filter.R1 + 1; r <= Filter.R2; r++) if (!IsRowHidden(r)) n++;
                return n;
            }
        }

        public bool IsCovered(int r, int c)
        {
            var m = MergeAt(r, c);
            return m != null && !m.IsAnchor(r, c);
        }

        public MergeRange MergeCells(int r1, int c1, int r2, int c2)
        {
            int rr1 = Math.Min(r1, r2), rr2 = Math.Max(r1, r2);
            int cc1 = Math.Min(c1, c2), cc2 = Math.Max(c1, c2);
            if (rr1 == rr2 && cc1 == cc2) return null;
            UnmergeRange(rr1, cc1, rr2, cc2);

            var anchor = Peek(rr1, cc1);
            for (int r = rr1; r <= rr2; r++)
            {
                for (int c = cc1; c <= cc2; c++)
                {
                    if (r == rr1 && c == cc1) continue;
                    var cell = Peek(r, c);
                    if (cell != null) SetRaw(r, c, "");
                }
            }
            if (anchor == null) Get(rr1, cc1, true);
            var m = new MergeRange { R1 = rr1, C1 = cc1, R2 = rr2, C2 = cc2 };
            Merges.Add(m);
            return m;
        }

        public void UnmergeAt(int r, int c)
        {
            var m = MergeAt(r, c);
            if (m == null) return;
            Merges.Remove(m);
        }

        private void UnmergeRange(int r1, int c1, int r2, int c2)
        {
            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                var m = Merges[i];
                bool overlap = !(m.R2 < r1 || m.R1 > r2 || m.C2 < c1 || m.C1 > c2);
                if (overlap) Merges.RemoveAt(i);
            }
        }

        public Cell Peek(int r, int c)
        {
            Dictionary<int, Cell> row;
            if (!Rows.TryGetValue(r, out row)) return null;
            Cell cell;
            return row.TryGetValue(c, out cell) ? cell : null;
        }

        public Cell Get(int r, int c, bool create)
        {
            if (!create) return Peek(r, c);
            Dictionary<int, Cell> row;
            if (!Rows.TryGetValue(r, out row))
            {
                row = new Dictionary<int, Cell>();
                Rows[r] = row;
            }
            Cell cell;
            if (!row.TryGetValue(c, out cell))
            {
                cell = new Cell();
                row[c] = cell;
            }
            return cell;
        }

        public void SetRaw(int r, int c, string raw)
        {
            raw = raw ?? "";
            var cell = Peek(r, c);
            if (cell == null)
            {
                if (raw.Length == 0) return;
                cell = Get(r, c, true);
                cell.Raw = raw;
                return;
            }
            cell.Raw = raw;
            if (raw.Length == 0 && cell.Style.IsDefault)
            {
                var row = Rows[r];
                row.Remove(c);
                if (row.Count == 0) Rows.Remove(r);
            }
        }

        public CellStyle StyleAt(int r, int c, bool create)
        {
            if (!create)
            {
                var cell = Peek(r, c);
                return cell == null ? null : cell.Style;
            }
            return Get(r, c, true).Style;
        }

        public int UsedRows
        {
            get
            {
                int max = 0;
                foreach (var kv in Rows)
                {
                    if (kv.Value.Count == 0) continue;
                    int rowMax = kv.Key;
                    if (rowMax > max) max = rowMax;
                }
                return max;
            }
        }

        public int UsedCols
        {
            get
            {
                int max = 0;
                foreach (var kv in Rows)
                    foreach (var c in kv.Value.Keys)
                        if (c > max) max = c;
                return max;
            }
        }

        public void InsertRow(int index)
        {
            var next = new Dictionary<int, Dictionary<int, Cell>>();
            foreach (var kv in Rows)
            {
                int nr = kv.Key >= index ? kv.Key + 1 : kv.Key;
                next[nr] = kv.Value;
            }
            Rows.Clear();
            foreach (var kv in next) Rows[kv.Key] = kv.Value;
            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                var m = Merges[i];
                if (index <= m.R1) { m.R1++; m.R2++; }
                else if (index <= m.R2) m.R2++;
            }
        }

        public void DeleteRow(int index)
        {
            var next = new Dictionary<int, Dictionary<int, Cell>>();
            foreach (var kv in Rows)
            {
                if (kv.Key == index) continue;
                int nr = kv.Key > index ? kv.Key - 1 : kv.Key;
                next[nr] = kv.Value;
            }
            Rows.Clear();
            foreach (var kv in next) Rows[kv.Key] = kv.Value;
            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                var m = Merges[i];
                if (index < m.R1) { m.R1--; m.R2--; }
                else if (index <= m.R2)
                {
                    if (m.R1 == m.R2) { Merges.RemoveAt(i); continue; }
                    m.R2--;
                }
            }
        }

        public void InsertCol(int index)
        {
            foreach (var kv in Rows)
            {
                var next = new Dictionary<int, Cell>();
                foreach (var ckv in kv.Value)
                {
                    int nc = ckv.Key >= index ? ckv.Key + 1 : ckv.Key;
                    next[nc] = ckv.Value;
                }
                kv.Value.Clear();
                foreach (var ckv in next) kv.Value[ckv.Key] = ckv.Value;
            }
            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                var m = Merges[i];
                if (index <= m.C1) { m.C1++; m.C2++; }
                else if (index <= m.C2) m.C2++;
            }
        }

        public void DeleteCol(int index)
        {
            foreach (var kv in Rows)
            {
                var next = new Dictionary<int, Cell>();
                foreach (var ckv in kv.Value)
                {
                    if (ckv.Key == index) continue;
                    int nc = ckv.Key > index ? ckv.Key - 1 : ckv.Key;
                    next[nc] = ckv.Value;
                }
                kv.Value.Clear();
                foreach (var ckv in next) kv.Value[ckv.Key] = ckv.Value;
            }
            for (int i = Merges.Count - 1; i >= 0; i--)
            {
                var m = Merges[i];
                if (index < m.C1) { m.C1--; m.C2--; }
                else if (index <= m.C2)
                {
                    if (m.C1 == m.C2) { Merges.RemoveAt(i); continue; }
                    m.C2--;
                }
            }
        }

        public bool IsEmpty
        {
            get
            {
                foreach (var kv in Rows)
                    foreach (var ckv in kv.Value)
                        if (ckv.Value.Raw.Length > 0 || !ckv.Value.Style.IsDefault) return false;
                return true;
            }
        }
    }

    public class Workbook
    {
        public List<SheetModel> Sheets = new List<SheetModel>();
        public int Active = 0;

        public static Workbook CreateBlank()
        {
            var wb = new Workbook();
            var sh = new SheetModel { Name = "Sheet1" };
            // 示例内容，便于一眼看出表格能力
            sh.SetRaw(0, 0, "项目");
            sh.SetRaw(0, 1, "数量");
            sh.SetRaw(0, 2, "单价");
            sh.SetRaw(0, 3, "金额");
            sh.SetRaw(1, 0, "NOVA 手绘键盘");
            sh.SetRaw(1, 1, "2");
            sh.SetRaw(1, 2, "399");
            sh.SetRaw(1, 3, "=B2*C2");
            sh.SetRaw(2, 0, "GDI+ 鼠标垫");
            sh.SetRaw(2, 1, "5");
            sh.SetRaw(2, 2, "59");
            sh.SetRaw(2, 3, "=B3*C3");
            sh.SetRaw(3, 0, "合计");
            sh.SetRaw(3, 3, "=SUM(D2:D3)");
            for (int c = 0; c < 4; c++)
            {
                var st = sh.StyleAt(0, c, true);
                st.Bold = true;
                st.Bg = Color.FromArgb(238, 241, 245);
            }
            var total = sh.StyleAt(3, 0, true);
            total.Bold = true;
            var total2 = sh.StyleAt(3, 3, true);
            total2.Bold = true;
            total2.NumFmt = 1;
            var money = sh.StyleAt(1, 3, true);
            money.NumFmt = 1;
            var money2 = sh.StyleAt(2, 3, true);
            money2.NumFmt = 1;
            wb.Sheets.Add(sh);
            return wb;
        }

        public static Workbook CreateEmpty()
        {
            var wb = new Workbook();
            wb.Sheets.Add(new SheetModel { Name = "Sheet1" });
            return wb;
        }

        public SheetModel Current
        {
            get
            {
                if (Sheets.Count == 0)
                {
                    Sheets.Add(new SheetModel { Name = "Sheet1" });
                    Active = 0;
                }
                Active = Math.Max(0, Math.Min(Sheets.Count - 1, Active));
                return Sheets[Active];
            }
        }

        public SheetModel ByName(string name)
        {
            if (string.IsNullOrEmpty(name)) return Current;
            foreach (var s in Sheets)
                if (string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) return s;
            return null;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace NovaOffice.Sheet
{
    public class CalcError
    {
        public string Code;
        public CalcError(string code) { Code = code; }
        public override string ToString() { return Code; }
    }

    public class RangeValue
    {
        public SheetModel Sheet;
        public int R1, C1, R2, C2;
    }

    public static class SheetUtil
    {
        public static string ColumnName(int index)
        {
            if (index < 0) return "?";
            int n = index + 1;
            var sb = new StringBuilder();
            while (n > 0)
            {
                int r = (n - 1) % 26;
                sb.Insert(0, (char)('A' + r));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }

        public static int ColumnIndex(string name)
        {
            if (string.IsNullOrEmpty(name)) return -1;
            int n = 0;
            foreach (char c in name.ToUpperInvariant())
            {
                if (c < 'A' || c > 'Z') return -1;
                n = n * 26 + (c - 'A' + 1);
            }
            return n - 1;
        }

        public static string Number(double v, int fmt)
        {
            try
            {
                switch (fmt)
                {
                    case 1: return v.ToString("#,##0.00", CultureInfo.InvariantCulture);
                    case 2: return (v * 100).ToString("0.##", CultureInfo.InvariantCulture) + "%";
                    case 3: return "¥" + v.ToString("#,##0.00", CultureInfo.InvariantCulture);
                    case 4:
                        if (v < 1 || v > 2958465) return v.ToString("0.##");
                        return DateTime.FromOADate(v).ToString("yyyy-MM-dd");
                    default:
                        if (Math.Abs(v - Math.Round(v)) < 1e-9 && Math.Abs(v) < 1e15)
                            return ((long)Math.Round(v)).ToString(CultureInfo.InvariantCulture);
                        return v.ToString("0.####", CultureInfo.InvariantCulture);
                }
            }
            catch { return v.ToString(CultureInfo.InvariantCulture); }
        }
    }

    /// <summary>表格公式引擎：支持单元格引用、区域、四则运算与常用函数。</summary>
    public class CalcEngine
    {
        private readonly Workbook _wb;
        private readonly Dictionary<string, object> _cache = new Dictionary<string, object>();
        private readonly HashSet<string> _visiting = new HashSet<string>();

        private static readonly Regex CellRegex = new Regex(
            @"\G(?:(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?",
            RegexOptions.Compiled);

        public CalcEngine(Workbook wb) { _wb = wb; }

        public void Clear() { _cache.Clear(); _visiting.Clear(); }

        public string Display(SheetModel sh, int r, int c)
        {
            var cell = sh.Peek(r, c);
            if (cell == null || string.IsNullOrEmpty(cell.Raw)) return "";
            if (cell.Raw[0] == '=')
            {
                object v = EvalCell(sh, r, c);
                if (v is CalcError) return ((CalcError)v).Code;
                if (v is double) return SheetUtil.Number((double)v, cell.Style.NumFmt);
                if (v == null) return "";
                return Convert.ToString(v, CultureInfo.InvariantCulture);
            }
            if (cell.Style.NumFmt > 0)
            {
                double d;
                if (double.TryParse(cell.Raw, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                    return SheetUtil.Number(d, cell.Style.NumFmt);
            }
            return cell.Raw;
        }

        public object EvalCell(SheetModel sh, int r, int c)
        {
            var cell = sh.Peek(r, c);
            if (cell == null || string.IsNullOrEmpty(cell.Raw)) return "";
            string raw = cell.Raw;
            if (raw[0] != '=')
            {
                double d;
                if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return d;
                return raw;
            }

            string key = sh.Name + "!" + r + "," + c;
            object cached;
            if (_cache.TryGetValue(key, out cached)) return cached;
            if (_visiting.Contains(key)) return new CalcError("#CIRC!");

            _visiting.Add(key);
            object val;
            try
            {
                var parser = new Parser(this, sh, raw.Substring(1));
                val = parser.ParseAll();
            }
            catch
            {
                val = new CalcError("#ERROR!");
            }
            _visiting.Remove(key);
            if (val == null) val = "";
            _cache[key] = val;
            return val;
        }

        public object EvalFormula(SheetModel sh, string formula)
        {
            try { return new Parser(this, sh, formula).ParseAll(); }
            catch { return new CalcError("#ERROR!"); }
        }

        public double ToNumber(object v)
        {
            if (v is double) return (double)v;
            if (v is int) return (int)v;
            if (v is bool) return (bool)v ? 1 : 0;
            if (v is string)
            {
                string s = (string)v;
                if (s.Length == 0) return 0;
                double d;
                if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return d;
            }
            throw new CalcException("#VALUE!");
        }

        public double? TryNumber(object v)
        {
            if (v is double) return (double)v;
            if (v is bool) return (bool)v ? 1 : 0;
            if (v is string)
            {
                double d;
                if (double.TryParse((string)v, NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return d;
            }
            return null;
        }

        public string ToText(object v)
        {
            if (v is string) return (string)v;
            if (v is double) return SheetUtil.Number((double)v, 0);
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            return "";
        }

        public IEnumerable<object> Flatten(object v)
        {
            var rv = v as RangeValue;
            if (rv == null)
            {
                yield return v;
                yield break;
            }
            int r1 = Math.Min(rv.R1, rv.R2), r2 = Math.Max(rv.R1, rv.R2);
            int c1 = Math.Min(rv.C1, rv.C2), c2 = Math.Max(rv.C1, rv.C2);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    yield return EvalCell(rv.Sheet, r, c);
        }

        private class Parser
        {
            private readonly CalcEngine _eng;
            private readonly SheetModel _sh;
            private readonly string _s;
            private int _i;

            public Parser(CalcEngine eng, SheetModel sh, string s)
            {
                _eng = eng; _sh = sh; _s = s ?? ""; _i = 0;
            }

            public object ParseAll()
            {
                var v = ParseComparison();
                return v;
            }

            private void Skip() { while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++; }
            private bool Eof { get { return _i >= _s.Length; } }
            private bool Peek(string token)
            {
                Skip();
                if (_i + token.Length > _s.Length) return false;
                return string.Compare(_s, _i, token, 0, token.Length, StringComparison.Ordinal) == 0;
            }
            private void Expect(char c)
            {
                Skip();
                if (_i < _s.Length && _s[_i] == c) _i++;
            }

            private object ParseComparison()
            {
                object left = ParseConcat();
                while (true)
                {
                    Skip();
                    string op = null;
                    if (Peek(">=")) op = ">=";
                    else if (Peek("<=")) op = "<=";
                    else if (Peek("<>")) op = "<>";
                    else if (Peek("=")) op = "=";
                    else if (Peek(">")) op = ">";
                    else if (Peek("<")) op = "<";
                    if (op == null) break;
                    _i += op.Length;
                    object right = ParseConcat();
                    left = Compare(left, right, op);
                }
                return left;
            }

            private object ParseConcat()
            {
                object left = ParseAdd();
                while (Peek("&"))
                {
                    _i++;
                    object right = ParseAdd();
                    if (left is CalcError) return left;
                    if (right is CalcError) return right;
                    left = _eng.ToText(left) + _eng.ToText(right);
                }
                return left;
            }

            private object ParseAdd()
            {
                object left = ParseMul();
                while (true)
                {
                    Skip();
                    if (_i >= _s.Length) break;
                    char c = _s[_i];
                    if (c != '+' && c != '-') break;
                    _i++;
                    object right = ParseMul();
                    left = Arith(left, right, c);
                }
                return left;
            }

            private object ParseMul()
            {
                object left = ParsePow();
                while (true)
                {
                    Skip();
                    if (_i >= _s.Length) break;
                    char c = _s[_i];
                    if (c != '*' && c != '/') break;
                    _i++;
                    object right = ParsePow();
                    left = Arith(left, right, c);
                }
                return left;
            }

            private object ParsePow()
            {
                object left = ParseUnary();
                while (Peek("^"))
                {
                    _i++;
                    object right = ParseUnary();
                    left = Arith(left, right, '^');
                }
                return left;
            }

            private object ParseUnary()
            {
                Skip();
                if (!Eof && _s[_i] == '-')
                {
                    _i++;
                    var v = ParseUnary();
                    if (v is CalcError) return v;
                    try { return -_eng.ToNumber(v); } catch (CalcException ce) { return new CalcError(ce.Code); }
                }
                if (!Eof && _s[_i] == '+') { _i++; return ParseUnary(); }
                return ParsePrimary();
            }

            private object ParsePrimary()
            {
                Skip();
                if (Eof) return new CalcError("#ERROR!");
                char ch = _s[_i];

                if (ch == '(')
                {
                    _i++;
                    var v = ParseComparison();
                    Expect(')');
                    return v;
                }
                if (ch == '"') return ParseString();
                if (char.IsDigit(ch) || ch == '.') return ParseNumber();
                if (ch == '\'' || char.IsLetter(ch))
                {
                    var m = CellRegex.Match(_s, _i);
                    if (m.Success && m.Index == _i)
                    {
                        int end = _i + m.Length;
                        if (end < _s.Length && (_s[end] == '('))
                        {
                            // 函数名
                        }
                        else
                        {
                            _i = end;
                            return ResolveRef(m);
                        }
                    }
                    string name = ParseIdent();
                    if (string.Equals(name, "TRUE", StringComparison.OrdinalIgnoreCase)) return 1d;
                    if (string.Equals(name, "FALSE", StringComparison.OrdinalIgnoreCase)) return 0d;
                    Skip();
                    if (!Eof && _s[_i] == '(')
                    {
                        _i++;
                        return ParseCall(name);
                    }
                    return new CalcError("#NAME?");
                }
                return new CalcError("#ERROR!");
            }

            private string ParseIdent()
            {
                int start = _i;
                while (_i < _s.Length && (char.IsLetterOrDigit(_s[_i]) || _s[_i] == '.' || _s[_i] == '_')) _i++;
                return _s.Substring(start, _i - start);
            }

            private string ParseString()
            {
                _i++;
                var sb = new StringBuilder();
                while (_i < _s.Length)
                {
                    char c = _s[_i++];
                    if (c == '"')
                    {
                        if (_i < _s.Length && _s[_i] == '"') { sb.Append('"'); _i++; continue; }
                        break;
                    }
                    sb.Append(c);
                }
                return sb.ToString();
            }

            private object ParseNumber()
            {
                int start = _i;
                bool dot = false;
                while (_i < _s.Length)
                {
                    char c = _s[_i];
                    if (char.IsDigit(c)) { _i++; continue; }
                    if (c == '.' && !dot) { dot = true; _i++; continue; }
                    if ((c == 'e' || c == 'E') && _i + 1 < _s.Length)
                    {
                        _i++;
                        if (_s[_i] == '+' || _s[_i] == '-') _i++;
                        continue;
                    }
                    break;
                }
                double d;
                if (double.TryParse(_s.Substring(start, _i - start), NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return d;
                return new CalcError("#NUM!");
            }

            private object ResolveRef(Match m)
            {
                string sheetName = m.Groups[1].Success ? m.Groups[1].Value : (m.Groups[2].Success ? m.Groups[2].Value : null);
                SheetModel sh = string.IsNullOrEmpty(sheetName) ? _sh : _eng._wb.ByName(sheetName);
                if (sh == null) return new CalcError("#REF!");
                int c1 = SheetUtil.ColumnIndex(m.Groups[3].Value);
                int r1;
                if (!int.TryParse(m.Groups[4].Value, out r1)) return new CalcError("#REF!");
                r1--;

                if (m.Groups[5].Success && m.Groups[6].Success)
                {
                    int c2 = SheetUtil.ColumnIndex(m.Groups[5].Value);
                    int r2;
                    if (!int.TryParse(m.Groups[6].Value, out r2)) return new CalcError("#REF!");
                    r2--;
                    if (c1 < 0 || c2 < 0 || r1 < 0 || r2 < 0) return new CalcError("#REF!");
                    return new RangeValue { Sheet = sh, R1 = r1, C1 = c1, R2 = r2, C2 = c2 };
                }
                if (c1 < 0 || r1 < 0) return new CalcError("#REF!");
                return _eng.EvalCell(sh, r1, c1);
            }

            private object ParseCall(string name)
            {
                var args = new List<object>();
                Skip();
                if (!Eof && _s[_i] == ')') { _i++; return CallFunc(name, args); }
                while (true)
                {
                    args.Add(ParseComparison());
                    Skip();
                    if (Eof) break;
                    if (_s[_i] == ',') { _i++; continue; }
                    if (_s[_i] == ')') { _i++; break; }
                    break;
                }
                return CallFunc(name, args);
            }

            private object Arith(object left, object right, char op)
            {
                if (left is CalcError) return left;
                if (right is CalcError) return right;
                try
                {
                    double a = _eng.ToNumber(left);
                    double b = _eng.ToNumber(right);
                    switch (op)
                    {
                        case '+': return a + b;
                        case '-': return a - b;
                        case '*': return a * b;
                        case '/':
                            if (Math.Abs(b) < 1e-12) return new CalcError("#DIV/0!");
                            return a / b;
                        case '^': return Math.Pow(a, b);
                    }
                }
                catch (CalcException ce) { return new CalcError(ce.Code); }
                catch { return new CalcError("#VALUE!"); }
                return new CalcError("#VALUE!");
            }

            private object Compare(object left, object right, string op)
            {
                if (left is CalcError) return left;
                if (right is CalcError) return right;
                double? a = _eng.TryNumber(left);
                double? b = _eng.TryNumber(right);
                int cmp;
                if (a.HasValue && b.HasValue) cmp = a.Value.CompareTo(b.Value);
                else cmp = string.Compare(_eng.ToText(left), _eng.ToText(right), StringComparison.OrdinalIgnoreCase);

                bool ok = false;
                switch (op)
                {
                    case "=": ok = cmp == 0; break;
                    case "<>": ok = cmp != 0; break;
                    case ">": ok = cmp > 0; break;
                    case "<": ok = cmp < 0; break;
                    case ">=": ok = cmp >= 0; break;
                    case "<=": ok = cmp <= 0; break;
                }
                return ok ? 1d : 0d;
            }

            private object CallFunc(string name, List<object> args)
            {
                name = (name ?? "").ToUpperInvariant();
                try
                {
                    switch (name)
                    {
                        case "SUM": return Aggregate(args, "sum");
                        case "AVERAGE": return Aggregate(args, "avg");
                        case "COUNT": return Aggregate(args, "count");
                        case "COUNTA": return Aggregate(args, "counta");
                        case "MIN": return Aggregate(args, "min");
                        case "MAX": return Aggregate(args, "max");
                        case "PRODUCT": return Aggregate(args, "product");
                        case "IF":
                            if (args.Count < 2) return new CalcError("#VALUE!");
                            return Truthy(args[0]) ? args[1] : (args.Count > 2 ? args[2] : 0d);
                        case "ROUND":
                            if (args.Count < 1) return new CalcError("#VALUE!");
                            {
                                double digits = args.Count > 1 ? _eng.ToNumber(args[1]) : 0;
                                return Math.Round(_eng.ToNumber(args[0]), (int)digits, MidpointRounding.AwayFromZero);
                            }
                        case "ABS": return Math.Abs(_eng.ToNumber(args[0]));
                        case "INT": return Math.Floor(_eng.ToNumber(args[0]));
                        case "SQRT": return Math.Sqrt(_eng.ToNumber(args[0]));
                        case "LEN": return (double)_eng.ToText(args[0]).Length;
                        case "LEFT":
                            {
                                int n = args.Count > 1 ? (int)_eng.ToNumber(args[1]) : 1;
                                string t = _eng.ToText(args[0]);
                                return t.Substring(0, Math.Min(Math.Max(0, n), t.Length));
                            }
                        case "RIGHT":
                            {
                                int n = args.Count > 1 ? (int)_eng.ToNumber(args[1]) : 1;
                                string t = _eng.ToText(args[0]);
                                n = Math.Min(Math.Max(0, n), t.Length);
                                return t.Substring(t.Length - n);
                            }
                        case "MID":
                            {
                                int start = (int)_eng.ToNumber(args[1]);
                                int len = (int)_eng.ToNumber(args[2]);
                                string t = _eng.ToText(args[0]);
                                start = Math.Max(0, start - 1);
                                if (start >= t.Length) return "";
                                return t.Substring(start, Math.Min(len, t.Length - start));
                            }
                        case "CONCATENATE":
                            {
                                var sb = new StringBuilder();
                                foreach (var a in args) sb.Append(_eng.ToText(a));
                                return sb.ToString();
                            }
                        case "UPPER": return _eng.ToText(args[0]).ToUpperInvariant();
                        case "LOWER": return _eng.ToText(args[0]).ToLowerInvariant();
                        case "TRIM": return _eng.ToText(args[0]).Trim();
                        case "TODAY": return DateTime.Today.ToOADate();
                        case "NOW": return DateTime.Now.ToOADate();
                        case "IFERROR":
                            if (args.Count < 2) return new CalcError("#VALUE!");
                            return args[0] is CalcError ? args[1] : args[0];
                        case "ISERROR": return args.Count > 0 && args[0] is CalcError ? 1d : 0d;
                        case "ISBLANK":
                            return args.Count > 0 && (args[0] == null || (args[0] is string && ((string)args[0]).Length == 0)) ? 1d : 0d;
                        case "ISNUMBER": return args.Count > 0 && _eng.TryNumber(args[0]).HasValue ? 1d : 0d;
                        case "ISTEXT": return args.Count > 0 && args[0] is string && ((string)args[0]).Length > 0 ? 1d : 0d;
                        case "AND":
                            {
                                bool any = false;
                                foreach (var a in args) foreach (var v in _eng.Flatten(a)) { any = true; if (!Truthy(v)) return 0d; }
                                return any ? 1d : 0d;
                            }
                        case "OR":
                            {
                                foreach (var a in args) foreach (var v in _eng.Flatten(a)) if (Truthy(v)) return 1d;
                                return 0d;
                            }
                        case "NOT": return args.Count > 0 && !Truthy(args[0]) ? 1d : 0d;
                        case "VLOOKUP": return VLookup(args, false);
                        case "HLOOKUP": return VLookup(args, true);
                        case "INDEX": return Index(args);
                        case "MATCH": return Match(args);
                        case "COUNTIF": return CountIf(args);
                        case "SUMIF": return SumIf(args);
                        case "ROUNDUP":
                            {
                                double digits = args.Count > 1 ? _eng.ToNumber(args[1]) : 0;
                                double scale = Math.Pow(10, digits);
                                double v = _eng.ToNumber(args[0]);
                                return Math.Ceiling(Math.Abs(v) * scale) / scale * Math.Sign(v);
                            }
                        case "ROUNDDOWN":
                            {
                                double digits = args.Count > 1 ? _eng.ToNumber(args[1]) : 0;
                                double scale = Math.Pow(10, digits);
                                double v = _eng.ToNumber(args[0]);
                                return Math.Floor(Math.Abs(v) * scale) / scale * Math.Sign(v);
                            }
                        case "MROUND":
                            {
                                double multiple = _eng.ToNumber(args[1]);
                                if (Math.Abs(multiple) < 1e-12) return 0d;
                                return Math.Round(_eng.ToNumber(args[0]) / multiple, MidpointRounding.AwayFromZero) * multiple;
                            }
                        case "CEILING":
                            {
                                double sig = args.Count > 1 ? _eng.ToNumber(args[1]) : 1;
                                if (Math.Abs(sig) < 1e-12) return 0d;
                                return Math.Ceiling(_eng.ToNumber(args[0]) / sig) * sig;
                            }
                        case "FLOOR":
                            {
                                double sig = args.Count > 1 ? _eng.ToNumber(args[1]) : 1;
                                if (Math.Abs(sig) < 1e-12) return 0d;
                                return Math.Floor(_eng.ToNumber(args[0]) / sig) * sig;
                            }
                        case "MOD":
                            {
                                double b = _eng.ToNumber(args[1]);
                                if (Math.Abs(b) < 1e-12) return new CalcError("#DIV/0!");
                                return _eng.ToNumber(args[0]) % b;
                            }
                        case "POWER": return Math.Pow(_eng.ToNumber(args[0]), _eng.ToNumber(args[1]));
                        case "EXP": return Math.Exp(_eng.ToNumber(args[0]));
                        case "LN": return Math.Log(_eng.ToNumber(args[0]));
                        case "LOG10": return Math.Log10(_eng.ToNumber(args[0]));
                        case "LOG":
                            {
                                double v = _eng.ToNumber(args[0]);
                                double b = args.Count > 1 ? _eng.ToNumber(args[1]) : 10;
                                return Math.Log(v, b);
                            }
                        case "PI": return Math.PI;
                        case "RADIANS": return _eng.ToNumber(args[0]) * Math.PI / 180;
                        case "DEGREES": return _eng.ToNumber(args[0]) * 180 / Math.PI;
                        case "DATE":
                            {
                                int y = (int)_eng.ToNumber(args[0]);
                                int m = (int)_eng.ToNumber(args[1]);
                                int d = (int)_eng.ToNumber(args[2]);
                                return new DateTime(y, 1, 1).AddMonths(m - 1).AddDays(d - 1).ToOADate();
                            }
                        case "YEAR": return (double)DateTime.FromOADate(_eng.ToNumber(args[0])).Year;
                        case "MONTH": return (double)DateTime.FromOADate(_eng.ToNumber(args[0])).Month;
                        case "DAY": return (double)DateTime.FromOADate(_eng.ToNumber(args[0])).Day;
                        case "HOUR": return (double)DateTime.FromOADate(_eng.ToNumber(args[0])).Hour;
                        case "MINUTE": return (double)DateTime.FromOADate(_eng.ToNumber(args[0])).Minute;
                        case "SECOND": return (double)DateTime.FromOADate(_eng.ToNumber(args[0])).Second;
                        case "FIND": return FindText(args, true);
                        case "SEARCH": return FindText(args, false);
                        case "SUBSTITUTE":
                            {
                                string t = _eng.ToText(args[0]);
                                string old = _eng.ToText(args[1]);
                                string neu = _eng.ToText(args[2]);
                                if (old.Length == 0) return t;
                                if (args.Count > 3) return ReplaceNth(t, old, neu, (int)_eng.ToNumber(args[3]));
                                return t.Replace(old, neu);
                            }
                        case "REPLACE":
                            {
                                string t = _eng.ToText(args[0]);
                                int start = (int)_eng.ToNumber(args[1]);
                                int len = (int)_eng.ToNumber(args[2]);
                                string neu = _eng.ToText(args[3]);
                                start = Math.Max(0, start - 1);
                                if (start >= t.Length) return t + neu;
                                return t.Substring(0, start) + neu + t.Substring(Math.Min(t.Length, start + len));
                            }
                        case "EXACT": return string.Equals(_eng.ToText(args[0]), _eng.ToText(args[1]), StringComparison.Ordinal) ? 1d : 0d;
                        case "MEDIAN": return Median(args);
                        case "LARGE": return Kth(args, true);
                        case "SMALL": return Kth(args, false);
                        case "RANK": return Rank(args);
                    }
                }
                catch (CalcException ce) { return new CalcError(ce.Code); }
                catch { return new CalcError("#VALUE!"); }
                return new CalcError("#NAME?");
            }

            private static bool Truthy(object v)
            {
                if (v is CalcError) return false;
                if (v is double) return Math.Abs((double)v) > 1e-12;
                if (v is bool) return (bool)v;
                string s = v as string;
                return !string.IsNullOrEmpty(s) && !string.Equals(s, "false", StringComparison.OrdinalIgnoreCase);
            }

            private static RangeValue AsRange(object v) { return v as RangeValue; }

            private int CmpValues(object a, object b)
            {
                double? na = _eng.TryNumber(a), nb = _eng.TryNumber(b);
                if (na.HasValue && nb.HasValue) return na.Value.CompareTo(nb.Value);
                return string.Compare(_eng.ToText(a), _eng.ToText(b), StringComparison.OrdinalIgnoreCase);
            }

            private bool ValueEquals(object a, object b) { return CmpValues(a, b) == 0; }

            private object VLookup(List<object> args, bool horizontal)
            {
                if (args.Count < 3) return new CalcError("#VALUE!");
                var rv = AsRange(args[1]);
                if (rv == null) return new CalcError("#VALUE!");
                int index = (int)_eng.ToNumber(args[2]);
                if (index < 1) return new CalcError("#VALUE!");
                bool approximate = args.Count > 3 ? Truthy(args[3]) : true;
                var sh = rv.Sheet;
                int r1 = Math.Min(rv.R1, rv.R2), r2 = Math.Max(rv.R1, rv.R2);
                int c1 = Math.Min(rv.C1, rv.C2), c2 = Math.Max(rv.C1, rv.C2);
                int count = horizontal ? (c2 - c1 + 1) : (r2 - r1 + 1);
                object lookup = args[0];
                int best = -1;

                for (int i = 0; i < count; i++)
                {
                    int r = horizontal ? r1 : r1 + i;
                    int c = horizontal ? c1 + i : c1;
                    object candidate = _eng.EvalCell(sh, r, c);
                    if (candidate is CalcError) continue;
                    if (!approximate)
                    {
                        if (ValueEquals(candidate, lookup)) { best = i; break; }
                    }
                    else
                    {
                        if (CmpValues(candidate, lookup) <= 0) best = i;
                        else break;
                    }
                }
                if (best < 0) return new CalcError("#N/A");
                int rr = horizontal ? r1 + index - 1 : r1 + best;
                int cc = horizontal ? c1 + best : c1 + index - 1;
                if (rr < r1 || rr > r2 || cc < c1 || cc > c2) return new CalcError("#REF!");
                return _eng.EvalCell(sh, rr, cc);
            }

            private object Index(List<object> args)
            {
                var rv = AsRange(args[0]);
                if (rv == null)
                {
                    if (args.Count == 1) return args[0];
                    return new CalcError("#VALUE!");
                }
                if (args.Count < 2) return new CalcError("#VALUE!");
                int r1 = Math.Min(rv.R1, rv.R2), r2 = Math.Max(rv.R1, rv.R2);
                int c1 = Math.Min(rv.C1, rv.C2), c2 = Math.Max(rv.C1, rv.C2);
                int rowNum = (int)_eng.ToNumber(args[1]);
                int colNum = args.Count > 2 ? (int)_eng.ToNumber(args[2]) : 1;
                if (r1 == r2 && args.Count == 2) { colNum = rowNum; rowNum = 1; }
                int rr = r1 + rowNum - 1, cc = c1 + colNum - 1;
                if (rowNum < 1 || colNum < 1 || rr > r2 || cc > c2) return new CalcError("#REF!");
                return _eng.EvalCell(rv.Sheet, rr, cc);
            }

            private object Match(List<object> args)
            {
                var rv = AsRange(args[1]);
                if (rv == null || args.Count < 2) return new CalcError("#N/A");
                int type = args.Count > 2 ? (int)_eng.ToNumber(args[2]) : 1;
                object lookup = args[0];
                int r1 = Math.Min(rv.R1, rv.R2), r2 = Math.Max(rv.R1, rv.R2);
                int c1 = Math.Min(rv.C1, rv.C2), c2 = Math.Max(rv.C1, rv.C2);
                int pos = 0, best = -1;
                for (int r = r1; r <= r2; r++)
                {
                    for (int c = c1; c <= c2; c++)
                    {
                        pos++;
                        object v = _eng.EvalCell(rv.Sheet, r, c);
                        if (v is CalcError) continue;
                        if (type == 0)
                        {
                            if (ValueEquals(v, lookup)) return (double)pos;
                        }
                        else
                        {
                            if (CmpValues(v, lookup) <= 0) best = pos;
                        }
                    }
                }
                return best < 0 ? (object)new CalcError("#N/A") : (double)best;
            }

            private bool CriteriaMatch(object v, string criteria)
            {
                if (criteria == null) criteria = "";
                criteria = criteria.Trim();
                string op = "=";
                if (criteria.StartsWith(">=")) { op = ">="; criteria = criteria.Substring(2); }
                else if (criteria.StartsWith("<=")) { op = "<="; criteria = criteria.Substring(2); }
                else if (criteria.StartsWith("<>")) { op = "<>"; criteria = criteria.Substring(2); }
                else if (criteria.StartsWith(">")) { op = ">"; criteria = criteria.Substring(1); }
                else if (criteria.StartsWith("<")) { op = "<"; criteria = criteria.Substring(1); }
                else if (criteria.StartsWith("=")) { op = "="; criteria = criteria.Substring(1); }

                if (op == "=" || op == "<>")
                {
                    if (criteria.IndexOf('*') >= 0 || criteria.IndexOf('?') >= 0)
                    {
                        string pat = "^" + Regex.Escape(criteria).Replace("\\*", ".*").Replace("\\?", ".") + "$";
                        bool ok = Regex.IsMatch(_eng.ToText(v), pat, RegexOptions.IgnoreCase);
                        return op == "=" ? ok : !ok;
                    }
                }
                int cmp = CmpValues(v, criteria);
                switch (op)
                {
                    case "=": return cmp == 0;
                    case "<>": return cmp != 0;
                    case ">": return cmp > 0;
                    case "<": return cmp < 0;
                    case ">=": return cmp >= 0;
                    case "<=": return cmp <= 0;
                }
                return false;
            }

            private object CountIf(List<object> args)
            {
                var rv = AsRange(args[0]);
                if (rv == null || args.Count < 2) return new CalcError("#VALUE!");
                string criteria = _eng.ToText(args[1]);
                int count = 0;
                int r1 = Math.Min(rv.R1, rv.R2), r2 = Math.Max(rv.R1, rv.R2);
                int c1 = Math.Min(rv.C1, rv.C2), c2 = Math.Max(rv.C1, rv.C2);
                for (int r = r1; r <= r2; r++)
                    for (int c = c1; c <= c2; c++)
                        if (CriteriaMatch(_eng.EvalCell(rv.Sheet, r, c), criteria)) count++;
                return (double)count;
            }

            private object SumIf(List<object> args)
            {
                var rv = AsRange(args[0]);
                if (rv == null || args.Count < 2) return new CalcError("#VALUE!");
                var sumRange = args.Count > 2 ? AsRange(args[2]) : rv;
                if (sumRange == null) return new CalcError("#VALUE!");
                string criteria = _eng.ToText(args[1]);
                double sum = 0;
                int r1 = Math.Min(rv.R1, rv.R2), c1 = Math.Min(rv.C1, rv.C2);
                int sr1 = Math.Min(sumRange.R1, sumRange.R2), sc1 = Math.Min(sumRange.C1, sumRange.C2);
                int rows = Math.Abs(rv.R2 - rv.R1) + 1, cols = Math.Abs(rv.C2 - rv.C1) + 1;
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        object v = _eng.EvalCell(rv.Sheet, r1 + r, c1 + c);
                        if (!CriteriaMatch(v, criteria)) continue;
                        double? n = _eng.TryNumber(_eng.EvalCell(sumRange.Sheet, sr1 + r, sc1 + c));
                        if (n.HasValue) sum += n.Value;
                    }
                }
                return sum;
            }

            private List<double> Numbers(List<object> args)
            {
                var list = new List<double>();
                foreach (var a in args)
                    foreach (var v in _eng.Flatten(a))
                    {
                        double? n = _eng.TryNumber(v);
                        if (n.HasValue) list.Add(n.Value);
                    }
                return list;
            }

            private object Median(List<object> args)
            {
                var list = Numbers(args);
                if (list.Count == 0) return new CalcError("#NUM!");
                list.Sort();
                int mid = list.Count / 2;
                return list.Count % 2 == 1 ? list[mid] : (list[mid - 1] + list[mid]) / 2;
            }

            private object Kth(List<object> args, bool large)
            {
                var list = Numbers(new List<object> { args[0] });
                int k = (int)_eng.ToNumber(args[1]);
                if (k < 1 || k > list.Count) return new CalcError("#NUM!");
                list.Sort();
                return large ? list[list.Count - k] : list[k - 1];
            }

            private object Rank(List<object> args)
            {
                double v = _eng.ToNumber(args[0]);
                var rv = AsRange(args[1]);
                if (rv == null) return new CalcError("#N/A");
                bool ascending = args.Count > 2 && Math.Abs(_eng.ToNumber(args[2])) > 1e-12;
                int rank = 1;
                int r1 = Math.Min(rv.R1, rv.R2), r2 = Math.Max(rv.R1, rv.R2);
                int c1 = Math.Min(rv.C1, rv.C2), c2 = Math.Max(rv.C1, rv.C2);
                for (int r = r1; r <= r2; r++)
                    for (int c = c1; c <= c2; c++)
                    {
                        double? n = _eng.TryNumber(_eng.EvalCell(rv.Sheet, r, c));
                        if (!n.HasValue) continue;
                        if (ascending ? n.Value < v : n.Value > v) rank++;
                    }
                return (double)rank;
            }

            private object FindText(List<object> args, bool caseSensitive)
            {
                string find = _eng.ToText(args[0]);
                string within = _eng.ToText(args[1]);
                int start = args.Count > 2 ? (int)_eng.ToNumber(args[2]) : 1;
                start = Math.Max(1, start) - 1;
                if (start > within.Length) return new CalcError("#VALUE!");
                int idx = within.IndexOf(find, start, caseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);
                return idx < 0 ? (object)new CalcError("#VALUE!") : (double)(idx + 1);
            }

            private static string ReplaceNth(string text, string oldValue, string newValue, int n)
            {
                if (n < 1) return text;
                int idx = -1, from = 0;
                for (int i = 0; i < n; i++)
                {
                    idx = text.IndexOf(oldValue, from, StringComparison.Ordinal);
                    if (idx < 0) return text;
                    from = idx + oldValue.Length;
                }
                return text.Substring(0, idx) + newValue + text.Substring(idx + oldValue.Length);
            }

            private object Aggregate(List<object> args, string mode)
            {
                double sum = 0;
                int count = 0;
                int nonEmpty = 0;
                double min = double.MaxValue, max = double.MinValue;
                double prod = 1;

                foreach (var arg in args)
                {
                    foreach (var v in _eng.Flatten(arg))
                    {
                        if (v is CalcError) return v;
                        if (v == null) continue;
                        if (v is string && ((string)v).Length == 0) continue;
                        if (!(v is string)) nonEmpty++;
                        else nonEmpty++;
                        double? num = _eng.TryNumber(v);
                        if (num.HasValue)
                        {
                            sum += num.Value;
                            count++;
                            prod *= num.Value;
                            if (num.Value < min) min = num.Value;
                            if (num.Value > max) max = num.Value;
                        }
                    }
                }

                switch (mode)
                {
                    case "sum": return sum;
                    case "avg": return count == 0 ? new CalcError("#DIV/0!") : (object)(sum / count);
                    case "count": return (double)count;
                    case "counta": return (double)nonEmpty;
                    case "min": return count == 0 ? 0d : min;
                    case "max": return count == 0 ? 0d : max;
                    case "product": return count == 0 ? 0d : prod;
                }
                return new CalcError("#NAME?");
            }
        }
    }

    public class CalcException : Exception
    {
        public string Code;
        public CalcException(string code) { Code = code; }
    }
}

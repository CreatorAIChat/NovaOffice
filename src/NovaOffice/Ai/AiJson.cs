using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace NovaOffice.Ai
{
    /// <summary>极简 JSON 读写：不依赖任何第三方库，用于 AI 结构化结果解析。</summary>
    public static class AiJson
    {
        public static string Escape(string s)
        {
            if (s == null) return "";
            var sb = new StringBuilder(s.Length + 8);
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    default:
                        if (c < ' ') sb.Append("\\u").Append(((int)c).ToString("x4"));
                        else sb.Append(c);
                        break;
                }
            }
            return sb.ToString();
        }

        public static object Parse(string json)
        {
            if (json == null) throw new FormatException("JSON 为空");
            var p = new Parser(json);
            object v = p.ReadValue();
            p.SkipSpace();
            return v;
        }

        public static Dictionary<string, object> Obj(object o)
        {
            return o is Dictionary<string, object> ? (Dictionary<string, object>)o : null;
        }

        public static List<object> Arr(object o)
        {
            return o is List<object> ? (List<object>)o : null;
        }

        public static string Str(Dictionary<string, object> o, string key, string fallback = "")
        {
            if (o == null) return fallback;
            object v = o.ContainsKey(key) ? o[key] : null;
            if (v == null) return fallback;
            if (v is string) return (string)v;
            if (v is double) return ((double)v).ToString("0.##", CultureInfo.InvariantCulture);
            if (v is bool) return ((bool)v) ? "true" : "false";
            return fallback;
        }

        public static string[] Strings(Dictionary<string, object> o, string key)
        {
            var list = new List<string>();
            if (o == null || !o.ContainsKey(key)) return list.ToArray();
            var arr = Arr(o[key]);
            if (arr == null) return list.ToArray();
            foreach (var it in arr)
            {
                if (it == null) continue;
                if (it is string) list.Add((string)it);
                else if (it is double) list.Add(((double)it).ToString("0.##", CultureInfo.InvariantCulture));
                else if (it is bool) list.Add(((bool)it) ? "true" : "false");
            }
            return list.ToArray();
        }

        public static List<Dictionary<string, object>> Objects(Dictionary<string, object> o, string key)
        {
            var list = new List<Dictionary<string, object>>();
            if (o == null || !o.ContainsKey(key)) return list;
            var arr = Arr(o[key]);
            if (arr == null) return list;
            foreach (var it in arr)
            {
                var obj = Obj(it);
                if (obj != null) list.Add(obj);
            }
            return list;
        }

        public static string ExtractObject(string text)
        {
            if (text == null) return "";
            string t = text.Trim();
            if (t.StartsWith("```"))
            {
                int nl = t.IndexOf('\n');
                if (nl > 0) t = t.Substring(nl + 1);
                int fence = t.LastIndexOf("```", StringComparison.Ordinal);
                if (fence >= 0) t = t.Substring(0, fence);
            }
            int a = t.IndexOf('{');
            int b = t.LastIndexOf('}');
            if (a >= 0 && b > a) return t.Substring(a, b - a + 1);
            return t;
        }

        private sealed class Parser
        {
            private readonly string _s;
            private int _i;

            public Parser(string s) { _s = s; }

            public void SkipSpace()
            {
                while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++;
            }

            public object ReadValue()
            {
                SkipSpace();
                if (_i >= _s.Length) throw new FormatException("JSON 提前结束");
                char c = _s[_i];
                if (c == '{') return ReadObject();
                if (c == '[') return ReadArray();
                if (c == '"') return ReadString();
                if (c == 't') { Expect("true"); return true; }
                if (c == 'f') { Expect("false"); return false; }
                if (c == 'n') { Expect("null"); return null; }
                return ReadNumber();
            }

            private void Expect(string word)
            {
                if (_i + word.Length > _s.Length || _s.Substring(_i, word.Length) != word)
                    throw new FormatException("JSON 字面量错误：" + word);
                _i += word.Length;
            }

            private Dictionary<string, object> ReadObject()
            {
                var o = new Dictionary<string, object>();
                _i++; // {
                SkipSpace();
                if (_i < _s.Length && _s[_i] == '}') { _i++; return o; }
                while (_i < _s.Length)
                {
                    SkipSpace();
                    if (_s[_i] == '}') { _i++; break; }
                    string key = ReadString();
                    SkipSpace();
                    if (_i >= _s.Length || _s[_i] != ':') throw new FormatException("JSON 缺少冒号");
                    _i++;
                    o[key] = ReadValue();
                    SkipSpace();
                    if (_i < _s.Length && _s[_i] == ',') { _i++; continue; }
                    if (_i < _s.Length && _s[_i] == '}') { _i++; break; }
                    throw new FormatException("JSON 对象分隔错误");
                }
                return o;
            }

            private List<object> ReadArray()
            {
                var a = new List<object>();
                _i++; // [
                SkipSpace();
                if (_i < _s.Length && _s[_i] == ']') { _i++; return a; }
                while (_i < _s.Length)
                {
                    a.Add(ReadValue());
                    SkipSpace();
                    if (_i < _s.Length && _s[_i] == ',') { _i++; continue; }
                    if (_i < _s.Length && _s[_i] == ']') { _i++; break; }
                    throw new FormatException("JSON 数组分隔错误");
                }
                return a;
            }

            private string ReadString()
            {
                if (_i >= _s.Length || _s[_i] != '"') throw new FormatException("JSON 缺少字符串引号");
                _i++;
                var sb = new StringBuilder();
                while (_i < _s.Length)
                {
                    char c = _s[_i++];
                    if (c == '"') return sb.ToString();
                    if (c == '\\')
                    {
                        if (_i >= _s.Length) break;
                        char e = _s[_i++];
                        switch (e)
                        {
                            case '"': sb.Append('"'); break;
                            case '\\': sb.Append('\\'); break;
                            case '/': sb.Append('/'); break;
                            case 'b': sb.Append('\b'); break;
                            case 'f': sb.Append('\f'); break;
                            case 'n': sb.Append('\n'); break;
                            case 'r': sb.Append('\r'); break;
                            case 't': sb.Append('\t'); break;
                            case 'u':
                                if (_i + 4 <= _s.Length)
                                {
                                    int code = 0;
                                    for (int k = 0; k < 4; k++)
                                        code = code * 16 + Hex(_s[_i + k]);
                                    _i += 4;
                                    sb.Append((char)code);
                                }
                                break;
                            default: sb.Append(e); break;
                        }
                    }
                    else
                    {
                        // 容忍模型在字符串中直接换行
                        sb.Append(c);
                    }
                }
                throw new FormatException("JSON 字符串未闭合");
            }

            private static int Hex(char c)
            {
                if (c >= '0' && c <= '9') return c - '0';
                if (c >= 'a' && c <= 'f') return c - 'a' + 10;
                if (c >= 'A' && c <= 'F') return c - 'A' + 10;
                throw new FormatException("JSON 非法转义");
            }

            private double ReadNumber()
            {
                int start = _i;
                if (_i < _s.Length && (_s[_i] == '-' || _s[_i] == '+')) _i++;
                while (_i < _s.Length)
                {
                    char c = _s[_i];
                    if ((c >= '0' && c <= '9') || c == '.' || c == 'e' || c == 'E' || c == '-' || c == '+') _i++;
                    else break;
                }
                string num = _s.Substring(start, _i - start);
                double d;
                if (!double.TryParse(num, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                    throw new FormatException("JSON 数字非法：" + num);
                return d;
            }
        }
    }
}

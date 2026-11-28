using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using NovaOffice.Doc;

namespace NovaOffice.IO
{
    /// <summary>
    /// RTF 原生读取：自行解析控制字与文本组，不依赖 Word/WPS。
    /// 支持加粗、斜体、下划线、字号、段落与中文（\uN 与 \'hh）。
    /// </summary>
    public static class RtfReader
    {
        private sealed class State
        {
            public bool Bold, Italic, Underline;
            public float Size = 11f;
            public HAlign Align = HAlign.Left;
        }

        public static DocModel Load(string path)
        {
            string text;
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var sr = new StreamReader(fs, Encoding.Default, true))
                text = sr.ReadToEnd();
            return Parse(text);
        }

        public static DocModel Parse(string rtf)
        {
            var model = new DocModel();
            var stack = new Stack<State>();
            var st = new State();
            var runs = new List<DRun>();
            var buf = new StringBuilder();
            int cp = 936;
            int ucSkip = 1;
            int pendingSkip = 0;
            bool skipGroup = false;
            int skipDepth = 0;

            Action flush = () =>
            {
                if (buf.Length == 0) return;
                var r = new DRun
                {
                    Text = buf.ToString(),
                    Bold = st.Bold,
                    Italic = st.Italic,
                    Underline = st.Underline,
                    Size = st.Size,
                    Color = Color.FromArgb(24, 26, 30)
                };
                runs.Add(r);
                buf.Length = 0;
            };

            Action endPara = () =>
            {
                flush();
                var p = new DPara { Align = st.Align, SpaceAfter = 8f };
                if (runs.Count == 0) p.Runs.Add(new DRun { Text = "", Size = st.Size });
                else p.Runs.AddRange(runs);
                model.Paras.Add(p);
                runs.Clear();
            };

            int i = 0;
            while (i < rtf.Length)
            {
                char c = rtf[i];

                if (skipGroup)
                {
                    if (c == '{') { skipDepth++; i++; continue; }
                    if (c == '}') { skipDepth--; i++; if (skipDepth == 0) { skipGroup = false; if (stack.Count > 0) stack.Pop(); } continue; }
                    if (c == '\\')
                    {
                        i++;
                        if (i < rtf.Length && rtf[i] == '\'') i += 3;
                        else while (i < rtf.Length && char.IsLetter(rtf[i])) i++;
                        continue;
                    }
                    i++;
                    continue;
                }

                if (pendingSkip > 0)
                {
                    if (c == '\\' && i + 1 < rtf.Length && rtf[i + 1] == '\'') { i += 4; pendingSkip--; continue; }
                    pendingSkip--; i++; continue;
                }

                if (c == '{')
                {
                    stack.Push(new State { Bold = st.Bold, Italic = st.Italic, Underline = st.Underline, Size = st.Size, Align = st.Align });
                    i++;
                    continue;
                }
                if (c == '}')
                {
                    flush();
                    if (stack.Count > 0) st = stack.Pop();
                    i++;
                    continue;
                }
                if (c == '\\')
                {
                    i++;
                    if (i >= rtf.Length) break;
                    char k = rtf[i];
                    if (k == '\'')
                    {
                        if (i + 2 < rtf.Length)
                        {
                            int hex;
                            if (int.TryParse(rtf.Substring(i + 1, 2), System.Globalization.NumberStyles.HexNumber, null, out hex))
                            {
                                try { buf.Append(Encoding.GetEncoding(cp).GetString(new[] { (byte)hex })); }
                                catch { buf.Append((char)hex); }
                            }
                        }
                        i += 3;
                        continue;
                    }
                    if (k == '*') { i++; skipGroup = true; skipDepth = 1; continue; }
                    if (k == '\\' || k == '{' || k == '}') { buf.Append(k); i++; continue; }
                    if (k == '~') { buf.Append(' '); i++; continue; }
                    if (k == '-' || k == '_') { i++; continue; }

                    int wordStart = i;
                    while (i < rtf.Length && char.IsLetter(rtf[i])) i++;
                    string word = rtf.Substring(wordStart, i - wordStart);
                    bool neg = false;
                    if (i < rtf.Length && rtf[i] == '-') { neg = true; i++; }
                    int numStart = i;
                    while (i < rtf.Length && char.IsDigit(rtf[i])) i++;
                    int num = 0;
                    if (i > numStart) int.TryParse(rtf.Substring(numStart, i - numStart), out num);
                    if (neg) num = -num;
                    if (i < rtf.Length && rtf[i] == ' ') i++;

                    switch (word)
                    {
                        case "par": endPara(); break;
                        case "pard": st.Align = HAlign.Left; break;
                        case "ql": st.Align = HAlign.Left; break;
                        case "qc": st.Align = HAlign.Center; break;
                        case "qr": st.Align = HAlign.Right; break;
                        case "qj": st.Align = HAlign.Justify; break;
                        case "b": flush(); st.Bold = num != 0; break;
                        case "i": flush(); st.Italic = num != 0; break;
                        case "ul": flush(); st.Underline = num != 0; break;
                        case "ulnone": flush(); st.Underline = false; break;
                        case "fs": if (num > 0) { flush(); st.Size = num / 2f; } break;
                        case "tab": buf.Append('\t'); break;
                        case "line": buf.Append(' '); break;
                        case "u":
                            {
                                int code = num < 0 ? num + 65536 : num;
                                buf.Append((char)code);
                                pendingSkip = ucSkip;
                                break;
                            }
                        case "uc": ucSkip = Math.Max(0, num); break;
                        case "ansicpg": if (num > 0) cp = num; break;
                        case "fonttbl":
                        case "colortbl":
                        case "stylesheet":
                        case "info":
                        case "pict":
                        case "object":
                        case "header":
                        case "footer":
                            skipGroup = true; skipDepth = 1; break;
                    }
                    continue;
                }
                if (c == '\r' || c == '\n') { i++; continue; }

                buf.Append(c);
                i++;
            }

            if (runs.Count > 0 || buf.Length > 0) endPara();
            if (model.Paras.Count == 0)
            {
                var p = new DPara();
                p.Runs.Add(new DRun());
                model.Paras.Add(p);
            }
            return model;
        }
    }
}

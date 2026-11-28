using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;
using NovaOffice.UI;

namespace NovaOffice.Notes
{
    /// <summary>多页笔记编辑器：页列表、富文本、查找替换、.nvnb 存取。</summary>
    public class NotesEditor : UserControl, IEditor
    {
        private NoteBook _book = NoteBook.CreateBlank();
        private int _current;
        private bool _dirty;
        private bool _loading;
        private string _title = "未命名笔记";
        private readonly ListBox _pageList;
        private readonly TextBox _pageTitle;
        private readonly RichTextBox _text;
        private readonly Stack<string> _undo = new Stack<string>();
        private readonly Stack<string> _redo = new Stack<string>();
        private string _lastState = "";
        private DateTime _lastPush = DateTime.MinValue;

        public NotesEditor()
        {
            BackColor = Color.White;
            Font = UiScale.UiFont(9.5f);

            var side = new Panel { Dock = DockStyle.Left, Width = 210, BackColor = Color.FromArgb(247, 248, 250) };
            Controls.Add(side);
            side.Controls.Add(new Label { Text = "页面", Location = new Point(14, 12), Size = new Size(120, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.5f) });
            _pageList = new ListBox
            {
                Location = new Point(12, 34),
                Size = new Size(186, 440),
                Anchor = AnchorStyles.Top | AnchorStyles.Left,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(9f),
                IntegralHeight = false
            };
            _pageList.SelectedIndexChanged += PageChanged;
            side.Controls.Add(_pageList);

            var add = new Button { Text = "新建页", Location = new Point(12, 450), Size = new Size(88, 30), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            var del = new Button { Text = "删除页", Location = new Point(110, 450), Size = new Size(88, 30), Anchor = AnchorStyles.Top | AnchorStyles.Left };
            add.Click += (s, e) => AddPage();
            del.Click += (s, e) => DeletePage();
            side.Controls.Add(add); side.Controls.Add(del);
            side.Resize += (s, e) =>
            {
                _pageList.Height = Math.Max(80, side.Height - 110);
                add.Top = side.Height - 42;
                del.Top = side.Height - 42;
            };

            var right = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
            Controls.Add(right);
            right.BringToFront();

            _pageTitle = new TextBox
            {
                Location = new Point(22, 20),
                Size = new Size(600, 28),
                BorderStyle = BorderStyle.None,
                Font = UiScale.UiFont(15f, FontStyle.Bold),
                ForeColor = Theme.Text,
                BackColor = Color.White,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            _pageTitle.TextChanged += TitleChanged;
            right.Controls.Add(_pageTitle);

            var line = new Panel { Location = new Point(18, 54), Height = 1, Width = 600, BackColor = Theme.Line2, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            right.Controls.Add(line);

            _text = new RichTextBox
            {
                Location = new Point(18, 64),
                Size = new Size(600, 400),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                Font = UiScale.UiFont(10.5f),
                DetectUrls = true,
                HideSelection = false,
                AcceptsTab = true,
                ShowSelectionMargin = true
            };
            _text.TextChanged += TextChanged;
            right.Controls.Add(_text);
            right.Resize += (s, e) =>
            {
                line.Width = Math.Max(50, right.Width - 22);
                _pageTitle.Width = Math.Max(100, right.Width - 44);
                _text.Width = Math.Max(100, right.Width - 36);
                _text.Height = Math.Max(100, right.Height - 80);
            };

            _lastState = Snapshot();
        }

        public EditorKind Kind { get { return EditorKind.Notes; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty; } }
        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }
        public string SuggestedExt { get { return ".nvnb"; } }
        public string DefaultFileName { get { return "未命名笔记"; } }
        public string StatusInfo { get { return "笔记  ·  " + _book.Pages.Count + " 页  ·  " + _text.TextLength + " 字"; } }
        public event EventHandler StateChanged;

        public void NewBlank()
        {
            _book = NoteBook.CreateBlank();
            _title = "未命名笔记";
            Apply(_book);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = Snapshot();
            RaiseState();
        }

        public void LoadFile(string path)
        {
            _book = NoteBook.Load(path);
            _title = _book.Title;
            Apply(_book);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = Snapshot();
            RaiseState();
        }

        public void SaveTo(string path)
        {
            Capture();
            _book.Title = _title;
            NoteBook.Save(_book, path);
            _dirty = false;
            RaiseState();
        }

        public void Undo()
        {
            if (_undo.Count == 0) return;
            _redo.Push(Snapshot());
            Apply(NoteBook.FromXml(_undo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void Redo()
        {
            if (_redo.Count == 0) return;
            _undo.Push(Snapshot());
            Apply(NoteBook.FromXml(_redo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void ZoomIn() { _text.ZoomFactor = Math.Min(5f, _text.ZoomFactor + 0.1f); }
        public void ZoomOut() { _text.ZoomFactor = Math.Max(0.5f, _text.ZoomFactor - 0.1f); }
        public void ResetZoom() { _text.ZoomFactor = 1f; }
        public void MarkDirty() { _dirty = true; RaiseState(); }

        public void AddPage()
        {
            Capture();
            var p = new NotePage { Title = "第 " + (_book.Pages.Count + 1) + " 页" };
            _book.Pages.Add(p);
            _current = _book.Pages.Count - 1;
            RefreshPages();
            _pageList.SelectedIndex = _current;
            ApplyCurrent();
            _pageTitle.Focus();
            MarkDirty();
        }

        public void DeletePage()
        {
            if (_book.Pages.Count <= 1) return;
            if (MessageBox.Show(this, "删除当前页？", "笔记", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            Capture();
            _book.Pages.RemoveAt(_current);
            if (_current >= _book.Pages.Count) _current = _book.Pages.Count - 1;
            RefreshPages();
            _pageList.SelectedIndex = _current;
            ApplyCurrent();
            MarkDirty();
        }

        public void ToggleBold() { ToggleStyle(FontStyle.Bold); }
        public void ToggleItalic() { ToggleStyle(FontStyle.Italic); }
        public void ToggleUnderline() { ToggleStyle(FontStyle.Underline); }

        private void ToggleStyle(FontStyle style)
        {
            if (_text.SelectionLength == 0)
            {
                var f = _text.SelectionFont ?? _text.Font;
                _text.SelectionFont = new Font(f.FontFamily, f.Size, f.Style ^ style);
                return;
            }
            var sel = _text.SelectionFont;
            if (sel == null) return;
            _text.SelectionFont = new Font(sel.FontFamily, sel.Size, sel.Style ^ style);
            MarkDirty();
        }

        public void Bullet()
        {
            _text.SelectionBullet = !_text.SelectionBullet;
            MarkDirty();
        }

        public void ChooseFont()
        {
            using (var d = new FontDialog())
            {
                d.Font = _text.SelectionFont ?? _text.Font;
                if (d.ShowDialog(this) == DialogResult.OK)
                {
                    _text.SelectionFont = d.Font;
                    MarkDirty();
                }
            }
        }

        public void ChooseColor()
        {
            using (var d = new ColorDialog())
            {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                _text.SelectionColor = d.Color;
                MarkDirty();
            }
        }

        public bool FindNext(string text, bool matchCase)
        {
            if (string.IsNullOrEmpty(text)) return false;
            RichTextBoxFinds flags = RichTextBoxFinds.None;
            if (matchCase) flags |= RichTextBoxFinds.MatchCase;

            int start = _text.SelectionStart + _text.SelectionLength;
            int idx = _text.Find(text, start, flags);
            if (idx < 0 && start > 0) idx = _text.Find(text, 0, flags);
            if (idx < 0) return false;
            _text.Select(idx, text.Length);
            _text.ScrollToCaret();
            return true;
        }

        public bool ReplaceCurrent(string find, string replace, bool matchCase)
        {
            if (_text.SelectionLength > 0 && string.Equals(_text.SelectedText, find,
                matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase))
            {
                _text.SelectedText = replace;
                MarkDirty();
                return true;
            }
            return FindNext(find, matchCase);
        }

        public int ReplaceAll(string find, string replace, bool matchCase)
        {
            if (string.IsNullOrEmpty(find)) return 0;
            int count = 0;
            int pos = 0;
            RichTextBoxFinds flags = RichTextBoxFinds.None;
            if (matchCase) flags |= RichTextBoxFinds.MatchCase;

            while (true)
            {
                int idx = _text.Find(find, pos, flags);
                if (idx < 0) break;
                _text.Select(idx, find.Length);
                _text.SelectedText = replace;
                pos = idx + replace.Length;
                count++;
            }
            if (count > 0) MarkDirty();
            return count;
        }

        private void PageChanged(object sender, EventArgs e)
        {
            if (_loading || _pageList.SelectedIndex < 0 || _pageList.SelectedIndex == _current) return;
            Capture();
            _current = _pageList.SelectedIndex;
            ApplyCurrent();
        }

        private void TitleChanged(object sender, EventArgs e)
        {
            if (_loading || _current < 0 || _current >= _book.Pages.Count) return;
            _book.Pages[_current].Title = _pageTitle.Text;
            _book.Pages[_current].Modified = DateTime.Now;
            _pageList.Items[_current] = _pageTitle.Text;
            PushUndo();
            _dirty = true;
            RaiseState();
        }

        private void TextChanged(object sender, EventArgs e)
        {
            if (_loading || _current < 0 || _current >= _book.Pages.Count) return;
            _book.Pages[_current].Rtf = _text.Rtf;
            _book.Pages[_current].Modified = DateTime.Now;
            PushUndo();
            _dirty = true;
            RaiseState();
        }

        private void PushUndo()
        {
            var now = DateTime.Now;
            if ((now - _lastPush).TotalMilliseconds < 650) return;
            _undo.Push(_lastState);
            _redo.Clear();
            while (_undo.Count > 40) TrimOldest(_undo);
            _lastPush = now;
            _lastState = Snapshot();
        }

        private static void TrimOldest(Stack<string> st)
        {
            var tmp = new Stack<string>();
            while (st.Count > 1) tmp.Push(st.Pop());
            st.Pop();
            while (tmp.Count > 0) st.Push(tmp.Pop());
        }

        private void Capture()
        {
            if (_current >= 0 && _current < _book.Pages.Count)
            {
                _book.Pages[_current].Title = _pageTitle.Text;
                _book.Pages[_current].Rtf = _text.Rtf;
            }
        }

        private void Apply(NoteBook nb)
        {
            _loading = true;
            _book = nb;
            if (_book.Pages.Count == 0) _book.Pages.Add(new NotePage());
            _current = 0;
            RefreshPages();
            _pageList.SelectedIndex = 0;
            ApplyCurrent();
            _loading = false;
        }

        private void RefreshPages()
        {
            _loading = true;
            _pageList.Items.Clear();
            foreach (var p in _book.Pages) _pageList.Items.Add(p.Title);
            _loading = false;
        }

        private void ApplyCurrent()
        {
            _loading = true;
            var p = _book.Pages[_current];
            _pageTitle.Text = p.Title;
            _pageTitle.Select(0, 0);
            if (string.IsNullOrEmpty(p.Rtf)) _text.Text = ""; else _text.Rtf = p.Rtf;
            _loading = false;
        }

        private string Snapshot()
        {
            Capture();
            return _book.ToXml();
        }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }
    }
}




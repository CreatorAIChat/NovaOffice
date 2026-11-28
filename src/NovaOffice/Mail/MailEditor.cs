using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Net.Mail;
using System.Text;
using System.Windows.Forms;
using MessageBox = NovaOffice.UI.NovaMessageBox;
using NovaOffice.Core;
using NovaOffice.UI;

namespace NovaOffice.Mail
{
    /// <summary>邮件编辑器：EML 读写、附件、SMTP 发送。</summary>
    public class MailEditor : UserControl, IEditor
    {
        private MailDoc _doc = MailDoc.CreateBlank();
        private bool _dirty;
        private bool _loading;
        private string _title = "未命名邮件";
        private readonly TextBox _from;
        private readonly TextBox _to;
        private readonly TextBox _cc;
        private readonly TextBox _subject;
        private readonly TextBox _body;
        private readonly ListBox _files;
        private readonly Label _fileInfo;
        private readonly Panel _head;
        private readonly Panel _filePanel;
        private readonly Stack<string> _undo = new Stack<string>();
        private readonly Stack<string> _redo = new Stack<string>();
        private string _lastState = "";
        private DateTime _lastPush = DateTime.MinValue;

        public MailEditor()
        {
            BackColor = Color.FromArgb(244, 245, 247);
            Font = UiScale.UiFont(9.5f);

            var head = new Panel { Location = new Point(0, 0), Size = new Size(800, 154), BackColor = Color.White, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            _head = head;
            Controls.Add(head);
            _from = Field(head, "发件人", 16, 34, 330);
            _to = Field(head, "收件人", 356, 34, 330);
            _cc = Field(head, "抄送", 16, 74, 330);
            _subject = Field(head, "主题", 356, 74, 330);

            var filePanel = new Panel { Location = new Point(0, 154), Size = new Size(260, 120), BackColor = Color.White, Anchor = AnchorStyles.Top | AnchorStyles.Left };
            _filePanel = filePanel;
            Controls.Add(filePanel);
            _files = new ListBox
            {
                Location = new Point(10, 26),
                Size = new Size(240, 84),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(8.5f),
                IntegralHeight = false
            };
            filePanel.Controls.Add(_files);
            filePanel.Controls.Add(new Label { Text = "附件", Location = new Point(10, 4), Size = new Size(100, 18), ForeColor = Theme.Muted });
            _fileInfo = new Label { Location = new Point(10, 92), Size = new Size(240, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8f), Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right };
            filePanel.Controls.Add(_fileInfo);

            _body = new TextBox
            {
                Location = new Point(16, 176),
                Size = new Size(760, 300),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                Font = UiScale.UiFont(10f),
                Text = ""
            };
            Controls.Add(_body);
            _body.BringToFront();
            _files.BringToFront();

            _from.TextChanged += Changed;
            _to.TextChanged += Changed;
            _cc.TextChanged += Changed;
            _subject.TextChanged += Changed;
            _body.TextChanged += Changed;
            Resize += (s, e) => LayoutFields();
            LayoutFields();
            _lastState = Snapshot();
        }

        private TextBox Field(Panel parent, string label, int x, int y, int w)
        {
            var lab = new Label { Text = label, Location = new Point(x, y - 20), Size = new Size(w, 18), ForeColor = Theme.Muted, Font = UiScale.UiFont(8.3f) };
            parent.Controls.Add(lab);
            var box = new TextBox
            {
                Location = new Point(x, y),
                Size = new Size(w, 24),
                BorderStyle = BorderStyle.FixedSingle,
                Font = UiScale.UiFont(9.5f),
                Tag = lab
            };
            parent.Controls.Add(box);
            return box;
        }

        private void LayoutFields()
        {
            int w = Width;
            if (w < 600) return;
            int half = (w - 48) / 2;
            _head.Width = w;
            _to.Left = 16 + half + 16; _to.Width = half;
            _subject.Left = _to.Left; _subject.Width = half;
            _from.Width = half; _cc.Width = half;
            _subject.Width = half;
            if (_to.Tag is Control) { ((Control)_to.Tag).Left = _to.Left; ((Control)_to.Tag).Width = half; }
            if (_subject.Tag is Control) { ((Control)_subject.Tag).Left = _subject.Left; ((Control)_subject.Tag).Width = half; }
            if (_from.Tag is Control) ((Control)_from.Tag).Width = half;
            if (_cc.Tag is Control) ((Control)_cc.Tag).Width = half;
            _filePanel.Left = Math.Max(300, w - 270);
            _filePanel.Top = 154;
            _filePanel.Width = 250;
            _body.Top = 168;
            _body.Width = Math.Max(200, w - 300);
            _body.Height = Math.Max(100, Height - 182);
        }

        public EditorKind Kind { get { return EditorKind.Mail; } }
        public Control View { get { return this; } }
        public bool IsDirty { get { return _dirty; } }
        public bool CanUndo { get { return _undo.Count > 0; } }
        public bool CanRedo { get { return _redo.Count > 0; } }
        public string SuggestedExt { get { return ".eml"; } }
        public string DefaultFileName { get { return "未命名邮件"; } }
        public string StatusInfo
        {
            get
            {
                long bytes = 0;
                foreach (var a in _doc.Attachments) bytes += a.Data == null ? 0 : a.Data.Length;
                return "邮件  ·  " + _doc.Attachments.Count + " 个附件  ·  " + (bytes / 1024) + " KB  ·  " + (_body.TextLength) + " 字";
            }
        }
        public event EventHandler StateChanged;

        public void NewBlank()
        {
            _doc = MailDoc.CreateBlank();
            _title = "未命名邮件";
            Apply(_doc);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = Snapshot();
            RaiseState();
        }

        public void LoadFile(string path)
        {
            string text = File.ReadAllText(path, Encoding.UTF8);
            _doc = MailDoc.FromEml(text);
            _title = Path.GetFileNameWithoutExtension(path);
            Apply(_doc);
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            _lastState = Snapshot();
            RaiseState();
        }

        public void SaveTo(string path)
        {
            Capture();
            File.WriteAllText(path, _doc.ToEml(), new UTF8Encoding(false));
            _dirty = false;
            RaiseState();
        }

        public void Undo()
        {
            if (_undo.Count == 0) return;
            _redo.Push(Snapshot());
            Apply(MailDoc.FromEml(_undo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void Redo()
        {
            if (_redo.Count == 0) return;
            _undo.Push(Snapshot());
            Apply(MailDoc.FromEml(_redo.Pop()));
            _dirty = true;
            RaiseState();
        }

        public void ZoomIn() { _body.Font = UiScale.UiFont(Math.Min(22f, _body.Font.Size + 2f)); }
        public void ZoomOut() { _body.Font = UiScale.UiFont(Math.Max(8f, _body.Font.Size - 2f)); }
        public void ResetZoom() { _body.Font = UiScale.UiFont(10f); }
        public void MarkDirty() { _dirty = true; RaiseState(); }

        public string Subject { get { return _subject.Text; } }

        public void AttachFiles()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Multiselect = true;
                dlg.Title = "添加附件";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                foreach (string f in dlg.FileNames)
                {
                    try
                    {
                        var a = new MailAttachment
                        {
                            Name = Path.GetFileName(f),
                            Data = File.ReadAllBytes(f),
                            Mime = MimeOf(f)
                        };
                        _doc.Attachments.Add(a);
                    }
                    catch { }
                }
                Capture();
                _files.Items.Clear();
                foreach (var a in _doc.Attachments) _files.Items.Add(a.Name + "  (" + (a.Data.Length / 1024) + " KB)");
                _fileInfo.Text = _doc.Attachments.Count == 0 ? "无附件" : _doc.Attachments.Count + " 个附件";
                MarkDirty();
                Invalidate();
            }
        }

        public void RemoveAttachment()
        {
            int i = _files.SelectedIndex;
            if (i < 0 || i >= _doc.Attachments.Count) return;
            _doc.Attachments.RemoveAt(i);
            _files.Items.RemoveAt(i);
            _fileInfo.Text = _doc.Attachments.Count == 0 ? "无附件" : _doc.Attachments.Count + " 个附件";
            MarkDirty();
        }

        public void EditSmtp(IWin32Window owner)
        {
            Capture();
            using (var f = new SmtpForm(_doc))
            {
                if (f.ShowDialog(owner) == DialogResult.OK)
                    MessageBox.Show(owner, "SMTP 设置已保存，下次发送会自动带出。", "邮件", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        public void SendMail(IWin32Window owner)        {
            Capture();
            if (string.IsNullOrWhiteSpace(_doc.To))
            {
                MessageBox.Show(owner, "请先填写收件人。", "邮件", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (var f = new SmtpForm(_doc))
            {
                if (f.ShowDialog(owner) != DialogResult.OK) return;
                try
                {
                    using (var msg = new MailMessage())
                    {
                        msg.From = new MailAddress(string.IsNullOrWhiteSpace(_doc.From) ? f.User : _doc.From);
                        foreach (string addr in _doc.To.Split(new char[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                            msg.To.Add(addr.Trim());
                        foreach (string addr in _doc.Cc.Split(new char[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                            msg.CC.Add(addr.Trim());
                        msg.Subject = _doc.Subject;
                        msg.Body = _doc.Body;
                        msg.BodyEncoding = Encoding.UTF8;
                        msg.SubjectEncoding = Encoding.UTF8;
                        foreach (var a in _doc.Attachments)
                        {
                            var ms = new MemoryStream(a.Data);
                            msg.Attachments.Add(new System.Net.Mail.Attachment(ms, a.Name, a.Mime));
                        }
                        using (var smtp = new SmtpClient(f.Host, f.Port))
                        {
                            smtp.EnableSsl = f.Ssl;
                            if (!string.IsNullOrEmpty(f.User))
                                smtp.Credentials = new System.Net.NetworkCredential(f.User, f.Password);
                            smtp.Timeout = 30000;
                            smtp.Send(msg);
                        }
                    }
                    MessageBox.Show(owner, "邮件已发送。", "邮件", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(owner, "发送失败：" + ex.Message, "邮件", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void Apply(MailDoc d)
        {
            _loading = true;
            _doc = d;
            _from.Text = d.From;
            _to.Text = d.To;
            _cc.Text = d.Cc;
            _subject.Text = d.Subject;
            _body.Text = d.Body;
            _files.Items.Clear();
            foreach (var a in d.Attachments) _files.Items.Add(a.Name + "  (" + (a.Data.Length / 1024) + " KB)");
            _fileInfo.Text = d.Attachments.Count == 0 ? "无附件" : d.Attachments.Count + " 个附件";
            _loading = false;
        }

        private void Capture()
        {
            _doc.From = _from.Text.Trim();
            _doc.To = _to.Text.Trim();
            _doc.Cc = _cc.Text.Trim();
            _doc.Subject = _subject.Text;
            _doc.Body = _body.Text;
        }

        private string Snapshot()
        {
            Capture();
            return _doc.ToEml();
        }

        private void Changed(object sender, EventArgs e)
        {
            if (_loading) return;
            var now = DateTime.Now;
            if ((now - _lastPush).TotalMilliseconds > 600)
            {
                _undo.Push(_lastState);
                while (_undo.Count > 40) { var tmp = new Stack<string>(); foreach (var s in _undo) tmp.Push(s); tmp.Pop(); _undo.Clear(); foreach (var s in tmp) _undo.Push(s); }
                _lastPush = now;
            }
            _lastState = Snapshot();
            _dirty = true;
            RaiseState();
        }

        private void RaiseState()
        {
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }

        private static string MimeOf(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".png") return "image/png";
            if (ext == ".jpg" || ext == ".jpeg") return "image/jpeg";
            if (ext == ".gif") return "image/gif";
            if (ext == ".pdf") return "application/pdf";
            if (ext == ".txt") return "text/plain";
            if (ext == ".zip") return "application/zip";
            if (ext == ".docx") return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
            if (ext == ".xlsx") return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
            return "application/octet-stream";
        }
    }
}



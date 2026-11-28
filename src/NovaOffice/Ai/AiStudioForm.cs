using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.Ai
{
    /// <summary>AI 创作工作台：自然语言需求 → 原生文字 / 表格 / 演示，支持云端 API 与本地模型。</summary>
    public class AiStudioForm : Form
    {
        private const int HeaderH = 56;
        private const int RightW = 336;

        private AiSettings _settings;
        private readonly TextBox _prompt;
        private readonly TextBox _endpoint;
        private readonly TextBox _model;
        private readonly TextBox _key;
        private readonly Timer _anim;

        private AiOutputKind _kind = AiOutputKind.Doc;
        private bool _busy;
        private bool _showKey;
        private bool _closed;
        private int _tick;
        private string _status = Lang.S("就绪：填写需求后点击「生成并打开」。");
        private Color _statusColor = Theme.Muted;

        private Rectangle _leftCard, _rightCard;
        private Rectangle _closeRect, _genRect, _cancelRect, _testRect;
        private Rectangle[] _modeRects = new Rectangle[3];
        private Rectangle[] _presetRects = new Rectangle[6];
        private Rectangle _showKeyRect;
        private int _hover = -1;

        public AiGenerated Generated { get; private set; }

        public AiStudioForm()
        {
            _settings = AiSettings.Load();
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MaximizeBox = false;
            MinimizeBox = false;
            Size = new Size(1120, 760);
            MinimumSize = new Size(980, 680);
            DoubleBuffered = true;
            KeyPreview = true;
            BackColor = Theme.Paper;
            Font = Theme.F(9.5f);
            Text = Lang.S("NOVA AI 创作");
            Lang.Changed += OnLanguageChanged;

            _prompt = MakeBox(true);
            _prompt.Name = "AiPrompt";
            _prompt.Text = "";
            _endpoint = MakeBox(false);
            _endpoint.Name = "AiEndpoint";
            _endpoint.Text = _settings.Endpoint;
            _model = MakeBox(false);
            _model.Name = "AiModel";
            _model.Text = _settings.Model;
            _key = MakeBox(false);
            _key.Name = "AiKey";
            _key.Text = _settings.ApiKey;
            _key.UseSystemPasswordChar = true;

            _anim = new Timer { Interval = 90 };
            _anim.Tick += (s, e) =>
            {
                if (!_busy) return;
                _tick++;
                Invalidate(new Rectangle(_genRect.X - 30, _genRect.Y, _genRect.Width + 30, _genRect.Height));
            };

            LayoutControls();
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
        }

        private TextBox MakeBox(bool multiline)
        {
            var t = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Theme.Text,
                Font = Theme.F(multiline ? 10f : 9.5f),
                Multiline = multiline,
                AcceptsReturn = multiline,
                AcceptsTab = false,
                ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None,
                WordWrap = multiline
            };
            if (multiline) t.Height = 200;
            t.Enter += delegate { Invalidate(); };
            t.Leave += delegate { Invalidate(); };
            Controls.Add(t);
            return t;
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (Owner != null)
            {
                Location = new Point(Owner.Left + (Owner.Width - Width) / 2, Owner.Top + (Owner.Height - Height) / 2);
            }
            _prompt.Focus();
            LayoutControls();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutControls();
            Invalidate();
        }

        private void LayoutControls()
        {
            if (_prompt == null) return;
            int w = ClientSize.Width, h = ClientSize.Height;
            int top = HeaderH + 16;
            int bottom = 74;
            _rightCard = new Rectangle(w - 28 - RightW, top, RightW, Math.Max(300, h - top - bottom));
            _leftCard = new Rectangle(28, top, Math.Max(380, _rightCard.X - 20 - 28), _rightCard.Height);

            _closeRect = new Rectangle(w - 54, 0, 54, HeaderH);

            int modeY = _leftCard.Y + 52;
            int modeGap = 10;
            int modeW = (_leftCard.Width - 44 - modeGap * 2) / 3;
            for (int i = 0; i < 3; i++)
                _modeRects[i] = new Rectangle(_leftCard.X + 22 + i * (modeW + modeGap), modeY, modeW, 36);

            int promptTop = _leftCard.Y + 142;
            _prompt.SetBounds(_leftCard.X + 24, promptTop + 4, _leftCard.Width - 48,
                Math.Max(120, _leftCard.Bottom - promptTop - 48));

            int presetTop = _rightCard.Y + 52;
            int pw = (_rightCard.Width - 44 - 12) / 3;
            for (int i = 0; i < 6; i++)
                _presetRects[i] = new Rectangle(_rightCard.X + 22 + (i % 3) * (pw + 6),
                    presetTop + (i / 3) * 30, pw, 25);

            int fieldX = _rightCard.X + 22;
            int fieldW = _rightCard.Width - 44;
            _endpoint.SetBounds(fieldX + 8, _rightCard.Y + 148, fieldW - 16, 24);
            _model.SetBounds(fieldX + 8, _rightCard.Y + 207, fieldW - 16, 24);
            _key.SetBounds(fieldX + 8, _rightCard.Y + 266, fieldW - 64, 24);
            _showKeyRect = new Rectangle(fieldX + fieldW - 52, _rightCard.Y + 263, 50, 28);
            _testRect = new Rectangle(fieldX, _rightCard.Y + 342, fieldW, 32);

            int by = h - bottom + 20;
            _genRect = new Rectangle(w - 28 - 190, by, 190, 40);
            _cancelRect = new Rectangle(_genRect.X - 112, by, 100, 40);
        }

        // ---------------- 绘制 ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Theme.Paper);

            // 顶部黑条
            using (var b = new SolidBrush(Theme.Ink)) g.FillRectangle(b, 0, 0, Width, HeaderH);
            using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, 22, 16, 4, 24);
            Theme.UiText(g, Lang.S("AI 创作"), Theme.F(14f, FontStyle.Bold), Color.White, new Rectangle(38, 6, 240, 32), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "NOVA INTELLIGENT STUDIO", Theme.N(7.5f), Color.FromArgb(120, 130, 144), new Rectangle(38, 30, 260, 16), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("输入需求 · 直接生成 · 可继续编辑"), Theme.F(9f), Color.FromArgb(150, 160, 174),
                new Rectangle(Width - 430, 8, 350, 38), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            // 关闭按钮
            if (_hover == 20)
                using (var b = new SolidBrush(Theme.Warn)) g.FillRectangle(b, _closeRect);
            DrawClose(g);

            // 卡片
            Theme.FillRound(g, _leftCard, 12, Color.White);
            Theme.DrawRound(g, _leftCard, 12, Theme.Line, 1);
            Theme.FillRound(g, _rightCard, 12, Color.White);
            Theme.DrawRound(g, _rightCard, 12, Theme.Line, 1);

            // 左卡标题
            Theme.UiText(g, Lang.S("生成什么"), Theme.F(9f, FontStyle.Bold), Theme.Muted,
                new Rectangle(_leftCard.X + 22, _leftCard.Y + 18, 160, 22), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            DrawModes(g);

            Theme.UiText(g, Lang.S("需求描述"), Theme.F(11f, FontStyle.Bold), Theme.Text,
                new Rectangle(_leftCard.X + 24, _leftCard.Y + 96, 200, 24), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("写清楚主题、受众、页数/行数与风格，模型会直接产出可编辑文件。"), Theme.F(8.5f), Theme.Muted,
                new Rectangle(_leftCard.X + 24, _leftCard.Y + 118, _leftCard.Width - 48, 20), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            // 输入框容器
            var boxRect = new Rectangle(_prompt.Left - 10, _prompt.Top - 8, _prompt.Width + 20, _prompt.Height + 16);
            Theme.FillRound(g, boxRect, 8, Color.FromArgb(250, 251, 253));
            Theme.DrawRound(g, boxRect, 8, _prompt.Focused ? Theme.Accent : Theme.Line2, _prompt.Focused ? 1.4f : 1f);

            Theme.UiText(g, Lang.S("Ctrl + Enter 生成    ·    支持粘贴长需求 / 从其他文档复制"), Theme.F(8f), Theme.Muted,
                new Rectangle(_leftCard.X + 24, _leftCard.Bottom - 34, _leftCard.Width - 48, 20), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, _prompt.TextLength + Lang.S(" 字"), Theme.F(8f), Theme.Muted,
                new Rectangle(_leftCard.Right - 120, _leftCard.Bottom - 34, 96, 20), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            // 右卡
            Theme.UiText(g, Lang.S("模型连接"), Theme.F(11f, FontStyle.Bold), Theme.Text,
                new Rectangle(_rightCard.X + 22, _rightCard.Y + 18, 160, 22), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            bool local = IsLocalEndpoint();
            using (var b = new SolidBrush(local ? Theme.AccentDark : Theme.Blue))
                g.FillEllipse(b, _rightCard.X + 260, _rightCard.Y + 25, 7, 7);
            Theme.UiText(g, local ? Lang.S("本地模型") : Lang.S("云端 API"), Theme.F(8f), local ? Theme.AccentDark : Theme.Blue,
                new Rectangle(_rightCard.X + 272, _rightCard.Y + 18, 52, 22), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            DrawPresets(g);

            DrawField(g, Lang.S("API 端点"), _endpoint, _rightCard.Y + 126);
            DrawField(g, Lang.S("模型名称"), _model, _rightCard.Y + 185);
            DrawField(g, Lang.S("API Key（本地模型可留空）"), _key, _rightCard.Y + 244);
            if (_key.Focused) Theme.DrawRound(g, new Rectangle(_key.Left - 8, _key.Top - 4, _key.Width + 16, _key.Height + 8), 5, Theme.Accent, 1.2f);
            Theme.UiText(g, _showKey ? Lang.S("隐藏") : Lang.S("显示"), Theme.F(8.5f), _hover == 30 ? Theme.AccentDark : Theme.Muted,
                _showKeyRect, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);

            Theme.UiText(g, local ? Lang.S("本地端点无需 Key；Ollama 默认 11434，LM Studio 默认 1234。") : Lang.S("Key 仅保存在本机，并用 Windows DPAPI 加密。"),
                Theme.F(8f), Theme.Muted, new Rectangle(_rightCard.X + 22, _rightCard.Y + 300, _rightCard.Width - 44, 32),
                TextFormatFlags.Left | TextFormatFlags.WordBreak);

            bool testHot = _hover == 21;
            Theme.FillRound(g, _testRect, 7, testHot ? Theme.AccentSoft : Color.FromArgb(246, 247, 249));
            Theme.DrawRound(g, _testRect, 7, testHot ? Theme.Accent : Theme.Line2, 1);
            Theme.UiText(g, _busy ? Lang.S("正在连接…") : Lang.S("测试连接"), Theme.F(9f, FontStyle.Bold), Theme.Text,
                _testRect, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);

            // 状态区
            var statusRect = new Rectangle(_rightCard.X + 22, _rightCard.Y + 386, _rightCard.Width - 44, Math.Max(30, _rightCard.Bottom - (_rightCard.Y + 386) - 16));
            Theme.UiText(g, _busy ? "● " + _status : _status, Theme.F(8.5f), _statusColor, statusRect,
                TextFormatFlags.Left | TextFormatFlags.WordBreak);

            // 底部
            Theme.UiText(g, Lang.S("生成结果会作为未保存的新文档打开，可直接编辑并另存为 Office 文件。"), Theme.F(8.5f), Theme.Muted,
                new Rectangle(28, _genRect.Y + 2, Math.Max(200, _cancelRect.X - 48), 36), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            bool cancelHot = _hover == 22;
            Theme.FillRound(g, _cancelRect, 8, cancelHot ? Theme.Hover : Color.White);
            Theme.DrawRound(g, _cancelRect, 8, Theme.Line2, 1);
            Theme.UiText(g, Lang.S("取消"), Theme.F(9.5f), Theme.Text, _cancelRect, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);

            bool canGen = !_busy;
            Theme.FillRound(g, _genRect, 8, canGen ? Theme.Accent : Color.FromArgb(180, 220, 208));
            if (_hover == 23 && canGen) Theme.DrawRound(g, _genRect, 8, Theme.AccentDark, 1.2f);
            if (_busy)
            {
                DrawSpinner(g, new PointF(_genRect.X + 28, _genRect.Y + 20));
                Theme.UiText(g, Lang.S("生成中…"), Theme.F(10f, FontStyle.Bold), Color.White,
                    new Rectangle(_genRect.X + 44, _genRect.Y, _genRect.Width - 54, _genRect.Height), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
            else
            {
                Icons.Draw(g, "spark", new RectangleF(_genRect.X + 24, _genRect.Y + 11, 18, 18), Color.White);
                Theme.UiText(g, Lang.S("生成并打开"), Theme.F(10f, FontStyle.Bold), Color.White,
                    new Rectangle(_genRect.X + 48, _genRect.Y, _genRect.Width - 58, _genRect.Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            }

            using (var p = new Pen(Theme.Line)) g.DrawLine(p, 0, Height - 1, Width, Height - 1);
        }

        private void DrawModes(Graphics g)
        {
            string[] names = { Lang.S("文字文档"), Lang.S("电子表格"), Lang.S("演示文稿") };
            string[] icons = { "doc", "sheet", "slide" };
            for (int i = 0; i < 3; i++)
            {
                bool on = (int)_kind == i;
                bool hot = _hover == 10 + i;
                var r = _modeRects[i];
                Theme.FillRound(g, r, 7, on ? Theme.AccentSoft : (hot ? Theme.Hover : Color.FromArgb(249, 250, 252)));
                Theme.DrawRound(g, r, 7, on ? Theme.Accent : Theme.Line, on ? 1.4f : 1f);
                Icons.Draw(g, icons[i], new RectangleF(r.X + 12, r.Y + 9, 17, 17), on ? Theme.AccentDark : Theme.Muted);
                Theme.UiText(g, names[i], Theme.F(9f, on ? FontStyle.Bold : FontStyle.Regular), on ? Theme.AccentDark : Theme.Text,
                    new Rectangle(r.X + 34, r.Y, r.Width - 38, r.Height), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            }
        }

        private void DrawPresets(Graphics g)
        {
            for (int i = 0; i < AiSettings.Presets.Length && i < 6; i++)
            {
                bool hot = _hover == 40 + i;
                var r = _presetRects[i];
                bool selected = string.Equals(_settings.Provider, AiSettings.Presets[i].Name, StringComparison.Ordinal);
                Theme.FillRound(g, r, 6, selected ? Theme.AccentSoft : (hot ? Theme.Hover : Color.FromArgb(247, 248, 250)));
                Theme.DrawRound(g, r, 6, selected ? Theme.Accent : Theme.Line, 1);
                Theme.UiText(g, Lang.S(AiSettings.Presets[i].Name), Theme.F(8f, selected ? FontStyle.Bold : FontStyle.Regular),
                    selected ? Theme.AccentDark : Theme.Muted, r, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }

        private void DrawField(Graphics g, string label, TextBox box, int y)
        {
            Theme.UiText(g, label, Theme.F(8f, FontStyle.Bold), Theme.Muted,
                new Rectangle(_rightCard.X + 22, y, _rightCard.Width - 44, 18), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            var r = new Rectangle(box.Left - 8, box.Top - 4, box.Width + 16, box.Height + 8);
            Theme.FillRound(g, r, 5, Color.FromArgb(250, 251, 253));
            Theme.DrawRound(g, r, 5, box.Focused ? Theme.Accent : Theme.Line, box.Focused ? 1.3f : 1f);
        }

        private void DrawClose(Graphics g)
        {
            using (var p = new Pen(Color.White, 1.2f))
            {
                float cx = _closeRect.X + _closeRect.Width / 2f;
                float cy = _closeRect.Y + _closeRect.Height / 2f;
                g.DrawLine(p, cx - 7, cy - 7, cx + 7, cy + 7);
                g.DrawLine(p, cx + 7, cy - 7, cx - 7, cy + 7);
            }
        }

        private void DrawSpinner(Graphics g, PointF c)
        {
            float a = _tick * 24f;
            using (var p = new Pen(Color.FromArgb(255, 255, 255, 230), 2f))
            using (var b = new SolidBrush(Color.White))
            {
                g.DrawArc(p, c.X - 7, c.Y - 7, 14, 14, a, 250);
                g.FillEllipse(b, c.X - 2, c.Y - 2, 4, 4);
            }
        }

        // ---------------- 交互 ----------------

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hover = -1;
            if (_closeRect.Contains(e.Location)) hover = 20;
            else if (_testRect.Contains(e.Location)) hover = 21;
            else if (_cancelRect.Contains(e.Location)) hover = 22;
            else if (_genRect.Contains(e.Location)) hover = 23;
            else if (_showKeyRect.Contains(e.Location) && !_busy) hover = 30;
            else
            {
                for (int i = 0; i < 3; i++) if (_modeRects[i].Contains(e.Location)) hover = 10 + i;
                if (hover < 0) for (int i = 0; i < 6; i++) if (_presetRects[i].Contains(e.Location)) hover = 40 + i;
            }
            if (hover != _hover)
            {
                _hover = hover;
                Cursor = hover >= 0 ? Cursors.Hand : (e.Y < HeaderH ? Cursors.Default : Cursors.IBeam);
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = -1;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            if (_closeRect.Contains(e.Location))
            {
                _closed = true;
                Close();
                return;
            }
            if (_busy)
            {
                if (_cancelRect.Contains(e.Location))
                {
                    _closed = true;
                    Close();
                }
                return;
            }

            if (_testRect.Contains(e.Location)) { TestConnection(); return; }
            if (_cancelRect.Contains(e.Location)) { Close(); return; }
            if (_genRect.Contains(e.Location)) { StartGenerate(); return; }
            if (_showKeyRect.Contains(e.Location))
            {
                _showKey = !_showKey;
                _key.UseSystemPasswordChar = !_showKey;
                Invalidate();
                return;
            }
            for (int i = 0; i < 3; i++)
            {
                if (_modeRects[i].Contains(e.Location))
                {
                    _kind = (AiOutputKind)i;
                    Invalidate(new Rectangle(_modeRects[0].X, _modeRects[0].Y, _modeRects[2].Right - _modeRects[0].X, 40));
                    return;
                }
            }
            for (int i = 0; i < 6; i++)
            {
                if (_presetRects[i].Contains(e.Location))
                {
                    ApplyPreset(AiSettings.Presets[i]);
                    return;
                }
            }

            if (e.Y < HeaderH)
            {
                ReleaseCapture();
                SendMessage(Handle, 0xA1, 0x2, 0);
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.Enter))
            {
                StartGenerate();
                return true;
            }
            if (keyData == Keys.Escape)
            {
                _closed = true;
                Close();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void ApplyPreset(AiPreset p)
        {
            _settings.Provider = p.Name;
            if (!string.IsNullOrEmpty(p.Endpoint)) _endpoint.Text = p.Endpoint;
            else _endpoint.Text = "";
            if (!string.IsNullOrEmpty(p.Model)) _model.Text = p.Model;
            else _model.Text = "";
            _status = p.Hint;
            _statusColor = Theme.Muted;
            Invalidate();
        }

        private bool IsLocalEndpoint()
        {
            string e = (_endpoint.Text ?? "").ToLowerInvariant();
            return e.Contains("127.0.0.1") || e.Contains("localhost") || e.Contains("0.0.0.0");
        }

        private AiSettings ReadSettings()
        {
            return new AiSettings
            {
                Provider = _settings.Provider,
                Endpoint = _endpoint.Text.Trim(),
                Model = _model.Text.Trim(),
                ApiKey = _key.Text.Trim(),
                Temperature = 0.65,
                MaxTokens = 4096
            };
        }

        private void SetEnabled(bool on)
        {
            _prompt.Enabled = on;
            _endpoint.Enabled = on;
            _model.Enabled = on;
            _key.Enabled = on;
        }

        private void StartGenerate()
        {
            if (_busy) return;
            string req = (_prompt.Text ?? "").Trim();
            if (req.Length < 4)
            {
                _status = Lang.S("请先写清楚生成需求（至少 4 个字）。");
                _statusColor = Theme.Warn;
                Invalidate();
                _prompt.Focus();
                return;
            }
            var s = ReadSettings();
            string err = s.Validate();
            if (err != null)
            {
                _status = err;
                _statusColor = Theme.Warn;
                Invalidate();
                return;
            }

            _settings = s;
            s.Save();
            _busy = true;
            _status = Lang.S("正在准备请求…");
            _statusColor = Theme.Text;
            _tick = 0;
            _anim.Start();
            SetEnabled(false);
            Invalidate();

            var kind = _kind;
            Task.Run(() =>
            {
                try
                {
                    var result = AiGenerator.Generate(s, req, kind, msg => SafeStatus(msg));
                    UiCall(() => Finish(result));
                }
                catch (Exception ex)
                {
                    UiCall(() => Fail(ex.Message));
                }
            });
        }

        private void SafeStatus(string msg)
        {
            if (_closed) return;
            try { BeginInvoke(new Action(() => { if (!_closed) { _status = msg; _statusColor = Theme.Text; Invalidate(); } })); }
            catch { }
        }

        private void TestConnection()
        {
            if (_busy) return;
            var s = ReadSettings();
            string err = s.Validate();
            if (err != null)
            {
                _status = err;
                _statusColor = Theme.Warn;
                Invalidate();
                return;
            }
            s.Save();
            _busy = true;
            _status = Lang.S("正在测试连接…");
            _statusColor = Theme.Text;
            _anim.Start();
            SetEnabled(false);
            Invalidate();

            Task.Run(() =>
            {
                try
                {
                    string reply = AiClient.Chat(s, "你是连接测试助手。", "只回复：OK", 16, 0);
                    UiCall(() =>
                    {
                        _busy = false;
                        _anim.Stop();
                        SetEnabled(true);
                        _status = Lang.S("连接成功 · ") + (s.IsLocal ? Lang.S("本地模型") : Lang.S("云端 API")) + " · " + reply.Trim();
                        _statusColor = Theme.AccentDark;
                        Invalidate();
                    });
                }
                catch (Exception ex)
                {
                    UiCall(() =>
                    {
                        _busy = false;
                        _anim.Stop();
                        SetEnabled(true);
                        _status = Lang.S("连接失败：") + ex.Message;
                        _statusColor = Theme.Warn;
                        Invalidate();
                    });
                }
            });
        }

        private void UiCall(Action action)
        {
            if (_closed || IsDisposed) return;
            try
            {
                if (InvokeRequired) BeginInvoke(action);
                else action();
            }
            catch { }
        }

        private void Finish(AiGenerated result)
        {
            if (_closed) return;
            _busy = false;
            _anim.Stop();
            _closed = true;
            Generated = result;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void Fail(string msg)
        {
            if (_closed) return;
            _busy = false;
            _anim.Stop();
            SetEnabled(true);
            _status = msg;
            _statusColor = Theme.Warn;
            Invalidate();
        }

        private void OnLanguageChanged()
        {
            if (_closed) return;
            Text = Lang.S("NOVA AI 创作");
            Font = Theme.F(9.5f);
            _prompt.Font = Theme.F(10f);
            _endpoint.Font = Theme.F(9.5f);
            _model.Font = Theme.F(9.5f);
            _key.Font = Theme.F(9.5f);
            LayoutControls();
            Invalidate();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _closed = true;
            Lang.Changed -= OnLanguageChanged;
            _anim.Stop();
            base.OnFormClosed(e);
        }

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);
    }
}

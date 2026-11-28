using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.Resources
{
    /// <summary>
    /// 在线模板资源库：检索 / 预览封面 / 下载 / 直接在 NOVA 中打开。
    /// 纯 GDI+ 自绘卡片与详情面板；原生 TextBox 仅作为搜索输入桥接。
    /// </summary>
    public class TemplateLibraryForm : Form
    {
        private const int HeaderH = 62;
        private const int SideW = 196;
        private const int DetailW = 392;
        private const int FooterH = 46;
        private const int RowH = 88;

        private readonly CueTextBox _search;
        private readonly List<TemplateItem> _all = new List<TemplateItem>();
        private readonly List<TemplateItem> _items = new List<TemplateItem>();
        private readonly Dictionary<string, Image> _images = new Dictionary<string, Image>();
        private readonly List<string> _imageOrder = new List<string>();
        private readonly HashSet<string> _loading = new HashSet<string>();
        private readonly Timer _anim;

        private string _tab = "ALL";     // ALL / PPT / DOC / XLS / DOM
        private int _selected;
        private int _offset;
        private int _hoverRow = -1;
        private int _hoverButton = -1;
        private int _tick;
        private bool _remoteLoading;
        private bool _busy;
        private bool _closed;
        private string _status = Lang.S("正在准备模板目录…");
        private Color _statusColor = Theme.Muted;
        private string _remoteError;

        private Rectangle _closeRect;
        private Rectangle[] _tabRects = new Rectangle[5];
        private Rectangle[] _domRects = new Rectangle[5];
        private Rectangle _openRect, _downloadRect, _sourceRect, _refreshRect;
        private Rectangle _listCard, _detailCard;
        private int _listTop;
        private int _visibleRows;

        public string SelectedPath { get; private set; }
        public string SelectedTitle { get; private set; }
        public bool OpenAfterDownload { get; private set; }

        public TemplateLibraryForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            DoubleBuffered = true;
            KeyPreview = true;
            BackColor = Theme.Paper;
            Width = UiScale.I(1240);
            Height = UiScale.I(790);
            var wa = Screen.PrimaryScreen.WorkingArea;
            Width = Math.Min(Width, wa.Width - UiScale.I(24));
            Height = Math.Min(Height, wa.Height - UiScale.I(40));
            MinimumSize = new Size(Math.Min(1020, Width), Math.Min(650, Height));
            Font = UiScale.UiFont(9f);
            Text = Lang.S("NOVA 模板资源库");

            _search = new CueTextBox
            {
                BackColor = Color.White,
                ForeColor = Theme.Text,
                Font = UiScale.UiFont(10f),
                Cue = Lang.S("搜索模板名称、场景、标签…")
            };
            _search.TextChanged += delegate { RebuildFilter(); };
            _search.KeyDown += SearchKeyDown;
            Controls.Add(_search);

            _anim = new Timer { Interval = 80 };
            _anim.Tick += delegate
            {
                _tick++;
                if (_remoteLoading || _busy) Invalidate();
            };
            _anim.Start();

            _all.AddRange(TemplateCatalog.BuiltIn);
            RebuildFilter();
            LoadRemoteAsync();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (Owner != null)
                Location = new Point(Owner.Left + (Owner.Width - Width) / 2, Owner.Top + Math.Max(20, (Owner.Height - Height) / 2));
            LayoutControls();
            _search.Focus();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutControls();
            Invalidate();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _closed = true;
            _anim.Stop();
            foreach (var img in _images.Values) { try { img.Dispose(); } catch { } }
            _images.Clear();
            _imageOrder.Clear();
            base.OnFormClosed(e);
        }

        private void LayoutControls()
        {
            if (_search == null) return;
            int w = ClientSize.Width, h = ClientSize.Height;
            _closeRect = new Rectangle(w - UiScale.I(54), 0, UiScale.I(54), UiScale.I(HeaderH));

            int sideX = UiScale.I(16);
            int sideTop = UiScale.I(HeaderH + 16);
            int tabH = UiScale.I(38);
            for (int i = 0; i < 5; i++)
                _tabRects[i] = new Rectangle(sideX + UiScale.I(10), sideTop + UiScale.I(34) + i * (tabH + UiScale.I(6)),
                    UiScale.I(SideW - 20), tabH);

            int listX = sideX + UiScale.I(SideW) + UiScale.I(14);
            int detailX = w - UiScale.I(DetailW) - UiScale.I(18);
            int top = UiScale.I(HeaderH + 16);
            int bottom = h - UiScale.I(FooterH + 14);
            _listCard = new Rectangle(listX, top, Math.Max(UiScale.I(320), detailX - listX - UiScale.I(14)), bottom - top);
            _detailCard = new Rectangle(detailX, top, UiScale.I(DetailW), bottom - top);

            _listTop = _listCard.Y + UiScale.I(70);
            _visibleRows = Math.Max(1, (_listCard.Bottom - UiScale.I(18) - _listTop) / UiScale.I(RowH));

            _search.SetBounds(_listCard.X + UiScale.I(46), _listCard.Y + UiScale.I(20), _listCard.Width - UiScale.I(72), UiScale.I(24));
            _search.Visible = _tab != "DOM";

            int by = _detailCard.Y + _detailCard.Height - UiScale.I(94);
            _openRect = new Rectangle(_detailCard.X + UiScale.I(20), by, _detailCard.Width - UiScale.I(40), UiScale.I(38));
            _downloadRect = new Rectangle(_detailCard.X + UiScale.I(20), by + UiScale.I(46), UiScale.I(150), UiScale.I(36));
            _sourceRect = new Rectangle(_detailCard.X + UiScale.I(180), by + UiScale.I(46), _detailCard.Width - UiScale.I(200), UiScale.I(36));
            _refreshRect = new Rectangle(_listCard.Right - UiScale.I(96), _listCard.Y + UiScale.I(16), UiScale.I(78), UiScale.I(28));

            int dy = _listCard.Y + UiScale.I(74);
            int domH = UiScale.I(88);
            for (int i = 0; i < 5; i++)
                _domRects[i] = new Rectangle(_listCard.X + UiScale.I(18), dy + i * (domH + UiScale.I(10)),
                    _listCard.Width - UiScale.I(36), domH);
        }

        private void SelectTab(string tab)
        {
            _tab = tab;
            _selected = 0;
            _offset = 0;
            _hoverRow = -1;
            if (_search != null)
            {
                _search.Visible = _tab != "DOM";
                if (_tab == "DOM") _search.Text = "";
            }
            RebuildFilter();
            Invalidate();
        }

        // ---------------- 数据 ----------------

        private void LoadRemoteAsync()
        {
            _remoteLoading = true;
            _status = Lang.S("正在连接在线模板索引（首次约 1 MB）…");
            _statusColor = Theme.Text;
            Invalidate();
            Task.Run(() =>
            {
                string err;
                var list = TemplateCatalog.LoadRemote(false, out err);
                Ui(() =>
                {
                    _remoteLoading = false;
                    _remoteError = err;
                    if (list.Count > 0)
                    {
                        _all.Clear();
                        _all.AddRange(list);
                        _all.AddRange(TemplateCatalog.BuiltIn);
                        _status = Lang.S("在线 ") + list.Count + Lang.S(" 套 PPTX · 内置 ") + TemplateCatalog.BuiltIn.Count + Lang.S(" 套 DOCX/XLSX");
                        _statusColor = Theme.AccentDark;
                    }
                    else
                    {
                        _status = err ?? Lang.S("在线模板暂不可用，仍可使用内置模板。");
                        _statusColor = Theme.Warn;
                    }
                    _selected = 0;
                    _offset = 0;
                    RebuildFilter();
                    Invalidate();
                });
            });
        }

        private void RebuildFilter()
        {
            if (_search == null) return;
            string q = _search.Text.Trim().ToLowerInvariant();
            _items.Clear();
            foreach (var it in _all)
            {
                if (_tab == "PPT" && it.Kind != "PPT") continue;
                if (_tab == "DOC" && it.Kind != "DOC") continue;
                if (_tab == "XLS" && it.Kind != "XLS") continue;
                if (q.Length > 0 && !Match(it, q)) continue;
                _items.Add(it);
            }
            _offset = 0;
            _selected = 0;
            _hoverRow = -1;
            Invalidate();
        }

        private static bool Match(TemplateItem it, string q)
        {
            string hay = (it.Title + " " + it.Description + " " + it.Category + " " + it.Tags + " " + it.KindLabel + " " + it.SourceName).ToLowerInvariant();
            foreach (string part in q.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                if (!hay.Contains(part)) return false;
            return true;
        }

        private TemplateItem Current
        {
            get
            {
                if (_tab == "DOM") return null;
                return _selected >= 0 && _selected < _items.Count ? _items[_selected] : null;
            }
        }

        // ---------------- 绘制 ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Theme.Paper);

            // Header
            using (var b = new SolidBrush(Theme.Ink)) g.FillRectangle(b, 0, 0, Width, UiScale.I(HeaderH));
            using (var b = new SolidBrush(Theme.Accent)) g.FillRectangle(b, UiScale.I(22), UiScale.I(18), UiScale.I(4), UiScale.I(26));
            Theme.UiText(g, "模板资源库", UiScale.UiFont(15f, FontStyle.Bold), Color.White,
                new Rectangle(UiScale.I(38), UiScale.I(6), UiScale.I(260), UiScale.I(34)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "TEMPLATE EXCHANGE", UiScale.NumFont(7.5f), Color.FromArgb(118, 128, 142),
                new Rectangle(UiScale.I(38), UiScale.I(34), UiScale.I(260), UiScale.I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "全球免费模板 · 在线预览 · 直接下载 · 可编辑", UiScale.UiFont(9f), Color.FromArgb(150, 160, 174),
                new Rectangle(Width - UiScale.I(520), UiScale.I(8), UiScale.I(440), UiScale.I(44)),
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

            if (_hoverButton == 90)
                using (var b = new SolidBrush(Theme.Warn)) g.FillRectangle(b, _closeRect);
            DrawClose(g);

            DrawSidebar(g);
            if (_tab == "DOM") DrawDomestic(g);
            else DrawList(g);
            DrawDetail(g);

            // Footer status
            using (var p = new Pen(Theme.Line)) g.DrawLine(p, 0, Height - UiScale.I(FooterH), Width, Height - UiScale.I(FooterH));
            using (var b = new SolidBrush(Theme.Accent))
                g.FillEllipse(b, UiScale.I(18), Height - UiScale.I(30), UiScale.I(7), UiScale.I(7));
            Theme.UiText(g, _status, UiScale.UiFont(8.5f), _statusColor,
                new Rectangle(UiScale.I(32), Height - UiScale.I(FooterH), Width - UiScale.I(420), UiScale.I(FooterH)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("双击卡片预览并打开 · 滚轮翻页 · Esc 关闭"), UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(Width - UiScale.I(390), Height - UiScale.I(FooterH), UiScale.I(372), UiScale.I(FooterH)),
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
        }

        private void DrawClose(Graphics g)
        {
            using (var p = new Pen(Color.White, 1.2f))
            {
                float cx = _closeRect.X + _closeRect.Width / 2f, cy = _closeRect.Y + _closeRect.Height / 2f;
                float d = UiScale.F(7);
                g.DrawLine(p, cx - d, cy - d, cx + d, cy + d);
                g.DrawLine(p, cx + d, cy - d, cx - d, cy + d);
            }
        }

        private void DrawSidebar(Graphics g)
        {
            var card = new Rectangle(UiScale.I(16), UiScale.I(HeaderH + 16), UiScale.I(SideW),
                ClientSize.Height - UiScale.I(HeaderH + FooterH + 30));
            Theme.FillRound(g, card, UiScale.I(12), Color.White);
            Theme.DrawRound(g, card, UiScale.I(12), Theme.Line, 1);

            Theme.UiText(g, Lang.S("来源与类型"), UiScale.UiFont(9f, FontStyle.Bold), Theme.Muted,
                new Rectangle(card.X + UiScale.I(18), card.Y + UiScale.I(16), card.Width - UiScale.I(36), UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            string[] labels = { Lang.S("全部模板"), Lang.S("演示文稿"), Lang.S("文字文档"), Lang.S("电子表格"), Lang.S("国内站点") };
            string[] keys = { "ALL", "PPT", "DOC", "XLS", "DOM" };
            for (int i = 0; i < 5; i++)
            {
                var r = _tabRects[i];
                bool on = _tab == keys[i];
                bool hot = _hoverButton == 10 + i;
                Theme.FillRound(g, r, UiScale.I(7), on ? Theme.AccentSoft : (hot ? Theme.Hover : Color.FromArgb(250, 251, 253)));
                Theme.DrawRound(g, r, UiScale.I(7), on ? Theme.Accent : Theme.Line, 1);
                if (on)
                    using (var b = new SolidBrush(Theme.Accent))
                        g.FillRectangle(b, r.X + UiScale.I(9), r.Y + UiScale.I(8), UiScale.I(3), r.Height - UiScale.I(16));
                Theme.UiText(g, labels[i], UiScale.UiFont(9f, on ? FontStyle.Bold : FontStyle.Regular),
                    on ? Theme.AccentDark : Theme.Text,
                    new Rectangle(r.X + UiScale.I(20), r.Y, r.Width - UiScale.I(48), r.Height),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                int count = i == 4 ? TemplateCatalog.Domestic.Count : CountKind(keys[i]);
                Theme.UiText(g, count.ToString(), UiScale.NumFont(7.5f), Theme.Muted,
                    new Rectangle(r.Right - UiScale.I(30), r.Y, UiScale.I(22), r.Height),
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            }

            int infoY = _tabRects[4].Bottom + UiScale.I(18);
            Theme.UiText(g, Lang.S("许可提示"), UiScale.UiFont(8f, FontStyle.Bold), Theme.Muted,
                new Rectangle(card.X + UiScale.I(18), infoY, card.Width - UiScale.I(36), UiScale.I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("模板只存元数据与下载入口，不在安装包内预打包。每个模板都会显示来源、许可与署名要求。"),
                UiScale.UiFont(7.5f), Theme.Muted,
                new Rectangle(card.X + UiScale.I(18), infoY + UiScale.I(20), card.Width - UiScale.I(36), UiScale.I(74)),
                TextFormatFlags.Left | TextFormatFlags.WordBreak);

            using (var p = new Pen(Theme.Line)) g.DrawLine(p, card.X + UiScale.I(16), card.Bottom - UiScale.I(64), card.Right - UiScale.I(16), card.Bottom - UiScale.I(64));
            Theme.UiText(g, Lang.S("在线源：") + (_remoteLoading ? Lang.S("连接中…") : (_remoteError == null ? Lang.S("已连接") : Lang.S("离线缓存"))),
                UiScale.UiFont(7.5f), _remoteLoading ? Theme.Text : (_remoteError == null ? Theme.AccentDark : Theme.Warn),
                new Rectangle(card.X + UiScale.I(18), card.Bottom - UiScale.I(54), card.Width - UiScale.I(36), UiScale.I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "ppttemplate.ai · CC BY 4.0", UiScale.UiFont(7.5f), Theme.Muted,
                new Rectangle(card.X + UiScale.I(18), card.Bottom - UiScale.I(34), card.Width - UiScale.I(36), UiScale.I(18)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        private int CountKind(string kind)
        {
            if (kind == "ALL") return _all.Count;
            int n = 0;
            foreach (var it in _all) if (it.Kind == kind) n++;
            return n;
        }

        private void DrawList(Graphics g)
        {
            Theme.FillRound(g, _listCard, UiScale.I(12), Color.White);
            Theme.DrawRound(g, _listCard, UiScale.I(12), Theme.Line, 1);

            // 搜索框
            Icons.Draw(g, "search", new RectangleF(_listCard.X + UiScale.I(18), _listCard.Y + UiScale.I(20), UiScale.I(18), UiScale.I(18)), Theme.Muted);
            var sr = new Rectangle(_search.Left - UiScale.I(8), _search.Top - UiScale.I(7), _search.Width + UiScale.I(16), _search.Height + UiScale.I(14));
            Theme.DrawRound(g, sr, UiScale.I(5), _search.Focused ? Theme.Accent : Theme.Line, _search.Focused ? 1.2f : 1);

            Theme.UiText(g, Lang.S("共 ") + _items.Count + Lang.S(" 套"), UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(_listCard.Right - UiScale.I(196), _listCard.Y + UiScale.I(20), UiScale.I(92), UiScale.I(24)),
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            if (_hoverButton == 20)
                Theme.FillRound(g, _refreshRect, UiScale.I(6), Theme.Hover);
            Icons.Draw(g, "refresh", new RectangleF(_refreshRect.X + UiScale.I(8), _refreshRect.Y + UiScale.I(7), UiScale.I(14), UiScale.I(14)), Theme.Muted);
            Theme.UiText(g, Lang.S("刷新"), UiScale.UiFont(7.5f), Theme.Muted,
                new Rectangle(_refreshRect.X + UiScale.I(26), _refreshRect.Y, _refreshRect.Width - UiScale.I(28), _refreshRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            if (_remoteLoading && _items.Count == 0)
            {
                DrawLoading(g);
                return;
            }
            if (_items.Count == 0)
            {
                Theme.UiText(g, Lang.S("没有匹配的模板"), UiScale.UiFont(11f, FontStyle.Bold), Theme.Text,
                    new Rectangle(_listCard.X + UiScale.I(30), _listTop + UiScale.I(24), _listCard.Width - UiScale.I(60), UiScale.I(26)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, Lang.S("换个关键词，或点左侧「国内站点」浏览更多来源。"), UiScale.UiFont(8.5f), Theme.Muted,
                    new Rectangle(_listCard.X + UiScale.I(30), _listTop + UiScale.I(52), _listCard.Width - UiScale.I(60), UiScale.I(22)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                return;
            }

            int count = Math.Min(_visibleRows, _items.Count - _offset);
            for (int i = 0; i < count; i++)
            {
                int idx = _offset + i;
                var it = _items[idx];
                var row = new Rectangle(_listCard.X + UiScale.I(10), _listTop + i * UiScale.I(RowH),
                    _listCard.Width - UiScale.I(20), UiScale.I(RowH) - UiScale.I(4));
                bool sel = idx == _selected;
                if (sel)
                    Theme.FillRound(g, row, UiScale.I(8), Theme.AccentSoft);
                else if (_hoverRow == idx)
                    Theme.FillRound(g, row, UiScale.I(8), Theme.Hover);

                var cover = new Rectangle(row.X + UiScale.I(10), row.Y + UiScale.I(10), UiScale.I(104), UiScale.I(58));
                DrawCover(g, it, cover);

                int tx = cover.Right + UiScale.I(14);
                Theme.UiText(g, Theme.Ellipsis(g, it.Title, UiScale.UiFont(9.6f, FontStyle.Bold), row.Width - UiScale.I(180)),
                    UiScale.UiFont(9.6f, FontStyle.Bold), Theme.Text,
                    new Rectangle(tx, row.Y + UiScale.I(9), row.Width - UiScale.I(178), UiScale.I(22)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, Theme.Ellipsis(g, it.Description, UiScale.UiFont(8f), row.Width - UiScale.I(180)),
                    UiScale.UiFont(8f), Theme.Muted,
                    new Rectangle(tx, row.Y + UiScale.I(31), row.Width - UiScale.I(178), UiScale.I(20)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                string badge = it.KindLabel + "  ·  " + it.PagesLabel + "  ·  " + it.SourceName;
                Theme.UiText(g, badge, UiScale.UiFont(7.5f), it.Kind == "DOC" ? Theme.Blue : (it.Kind == "XLS" ? Theme.AccentDark : Theme.Text),
                    new Rectangle(tx, row.Y + UiScale.I(54), row.Width - UiScale.I(180), UiScale.I(18)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                Icons.Draw(g, "next", new RectangleF(row.Right - UiScale.I(32), row.Y + UiScale.I(28), UiScale.I(16), UiScale.I(16)),
                    sel ? Theme.AccentDark : Theme.Muted);
            }

            DrawListScroll(g);
        }

        private void DrawLoading(Graphics g)
        {
            int cx = _listCard.X + _listCard.Width / 2;
            int cy = _listTop + UiScale.I(80);
            float a = _tick * 28f;
            using (var p = new Pen(Theme.Accent, 2f))
                g.DrawArc(p, cx - UiScale.I(10), cy - UiScale.I(10), UiScale.I(20), UiScale.I(20), a, 260);
            Theme.UiText(g, Lang.S("正在加载在线模板索引…"), UiScale.UiFont(10f, FontStyle.Bold), Theme.Text,
                new Rectangle(_listCard.X + UiScale.I(20), cy + UiScale.I(26), _listCard.Width - UiScale.I(40), UiScale.I(24)),
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("首次会缓存到本机，之后秒开。内置 DOCX / XLSX 已可立即使用。"), UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(_listCard.X + UiScale.I(20), cy + UiScale.I(50), _listCard.Width - UiScale.I(40), UiScale.I(22)),
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private void DrawListScroll(Graphics g)
        {
            if (_items.Count <= _visibleRows) return;
            int trackX = _listCard.Right - UiScale.I(6);
            int trackY = _listTop;
            int trackH = _visibleRows * UiScale.I(RowH);
            using (var b = new SolidBrush(Color.FromArgb(235, 238, 242)))
                g.FillRectangle(b, trackX, trackY, UiScale.I(3), trackH);
            int thumbH = Math.Max(UiScale.I(24), trackH * _visibleRows / Math.Max(1, _items.Count));
            int maxOff = Math.Max(1, _items.Count - _visibleRows);
            int thumbY = trackY + (trackH - thumbH) * _offset / maxOff;
            using (var b = new SolidBrush(Theme.Muted))
                g.FillRectangle(b, trackX, thumbY, UiScale.I(3), thumbH);
        }

        private void DrawDomestic(Graphics g)
        {
            Theme.FillRound(g, _listCard, UiScale.I(12), Color.White);
            Theme.DrawRound(g, _listCard, UiScale.I(12), Theme.Line, 1);
            Theme.UiText(g, Lang.S("国内与海外源站"), UiScale.UiFont(12f, FontStyle.Bold), Theme.Text,
                new Rectangle(_listCard.X + UiScale.I(22), _listCard.Y + UiScale.I(18), _listCard.Width - UiScale.I(44), UiScale.I(26)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("这些站点提供免费模板，但下载可能需登录、附件为 RAR 或走站点页面。点「打开源站」用浏览器直达。"),
                UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(_listCard.X + UiScale.I(22), _listCard.Y + UiScale.I(44), _listCard.Width - UiScale.I(44), UiScale.I(22)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);

            for (int i = 0; i < Math.Min(5, TemplateCatalog.Domestic.Count); i++)
            {
                var s = TemplateCatalog.Domestic[i];
                var r = _domRects[i];
                bool hot = _hoverRow == 100 + i;
                Theme.FillRound(g, r, UiScale.I(8), hot ? Theme.Hover : Color.FromArgb(250, 251, 253));
                Theme.DrawRound(g, r, UiScale.I(8), Theme.Line, 1);
                Theme.UiText(g, s.Name, UiScale.UiFont(10f, FontStyle.Bold), Theme.Text,
                    new Rectangle(r.X + UiScale.I(16), r.Y + UiScale.I(12), r.Width - UiScale.I(120), UiScale.I(22)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, s.Badge, UiScale.UiFont(7.5f), Theme.AccentDark,
                    new Rectangle(r.Right - UiScale.I(82), r.Y + UiScale.I(12), UiScale.I(66), UiScale.I(22)),
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, s.Description, UiScale.UiFont(7.8f), Theme.Muted,
                    new Rectangle(r.X + UiScale.I(16), r.Y + UiScale.I(36), r.Width - UiScale.I(32), UiScale.I(20)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, Lang.S("许可：") + s.License, UiScale.UiFont(7.2f), Theme.Muted,
                    new Rectangle(r.X + UiScale.I(16), r.Y + UiScale.I(58), r.Width - UiScale.I(140), UiScale.I(18)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, Lang.S("打开源站 ↗"), UiScale.UiFont(8f, FontStyle.Bold), hot ? Theme.AccentDark : Theme.Text,
                    new Rectangle(r.Right - UiScale.I(130), r.Y + UiScale.I(54), UiScale.I(114), UiScale.I(22)),
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            }
        }

        private void DrawDetail(Graphics g)
        {
            Theme.FillRound(g, _detailCard, UiScale.I(12), Color.White);
            Theme.DrawRound(g, _detailCard, UiScale.I(12), Theme.Line, 1);

            if (_tab == "DOM")
            {
                Theme.UiText(g, Lang.S("源站直达"), UiScale.UiFont(13f, FontStyle.Bold), Theme.Text,
                    new Rectangle(_detailCard.X + UiScale.I(22), _detailCard.Y + UiScale.I(22), _detailCard.Width - UiScale.I(44), UiScale.I(28)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Theme.UiText(g, Lang.S("国内站点多使用压缩包或登录下载，NOVA 不绕过站点限制，直接打开源站更稳妥。"),
                    UiScale.UiFont(8.5f), Theme.Muted,
                    new Rectangle(_detailCard.X + UiScale.I(22), _detailCard.Y + UiScale.I(56), _detailCard.Width - UiScale.I(44), UiScale.I(66)),
                    TextFormatFlags.Left | TextFormatFlags.WordBreak);
                string[] tips = { Lang.S("第一PPT：免费、更新快，附件多为 RAR"), Lang.S("51PPT：免费 PPTX，页面直接下载"), Lang.S("OfficePLUS：中文商务模板，免费/会员并存"), Lang.S("PresentationGO：国际版式，需署名") };
                int y = _detailCard.Y + UiScale.I(138);
                foreach (var tip in tips)
                {
                    using (var b = new SolidBrush(Theme.Accent))
                        g.FillEllipse(b, _detailCard.X + UiScale.I(24), y + UiScale.I(8), UiScale.I(5), UiScale.I(5));
                    Theme.UiText(g, tip, UiScale.UiFont(8f), Theme.Muted,
                        new Rectangle(_detailCard.X + UiScale.I(38), y, _detailCard.Width - UiScale.I(60), UiScale.I(20)),
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    y += UiScale.I(24);
                }
                return;
            }

            var it = Current;
            if (it == null)
            {
                Theme.UiText(g, Lang.S("选择左侧模板查看详情"), UiScale.UiFont(10f), Theme.Muted,
                    _detailCard, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                return;
            }

            // 大封面
            var hero = new Rectangle(_detailCard.X + UiScale.I(20), _detailCard.Y + UiScale.I(18), _detailCard.Width - UiScale.I(40), UiScale.I(196));
            DrawCover(g, it, hero, true);

            int x = _detailCard.X + UiScale.I(22);
            int tw = _detailCard.Width - UiScale.I(44);
            Theme.UiText(g, Theme.Ellipsis(g, it.Title, UiScale.UiFont(12f, FontStyle.Bold), tw), UiScale.UiFont(12f, FontStyle.Bold), Theme.Text,
                new Rectangle(x, hero.Bottom + UiScale.I(14), tw, UiScale.I(26)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            string meta = it.KindLabel + "   ·   " + it.PagesLabel + "   ·   " + it.Category;
            Theme.UiText(g, meta, UiScale.UiFont(8f), it.Kind == "DOC" ? Theme.Blue : (it.Kind == "XLS" ? Theme.AccentDark : Theme.Muted),
                new Rectangle(x, hero.Bottom + UiScale.I(40), tw, UiScale.I(20)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            Theme.UiText(g, it.Description, UiScale.UiFont(8.2f), Theme.Muted,
                new Rectangle(x, hero.Bottom + UiScale.I(64), tw, UiScale.I(62)), TextFormatFlags.Left | TextFormatFlags.WordBreak);

            int sy = hero.Bottom + UiScale.I(132);
            Theme.UiText(g, Lang.S("来源：") + it.SourceName, UiScale.UiFont(7.8f), Theme.Text,
                new Rectangle(x, sy, tw, UiScale.I(18)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Theme.Ellipsis(g, Lang.S("许可：") + it.License, UiScale.UiFont(7.5f), tw), UiScale.UiFont(7.5f), Theme.Muted,
                new Rectangle(x, sy + UiScale.I(18), tw, UiScale.I(32)), TextFormatFlags.Left | TextFormatFlags.WordBreak);

            if (it.PreviewUrls.Count > 1)
            {
                int py = _openRect.Y - UiScale.I(82);
                if (py >= sy + UiScale.I(52))
                {
                    Theme.UiText(g, Lang.S("页面预览"), UiScale.UiFont(7.5f, FontStyle.Bold), Theme.Muted,
                        new Rectangle(x, py, tw, UiScale.I(18)), TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    int thumbW = (tw - UiScale.I(18)) / 4;
                    for (int i = 1; i < it.PreviewUrls.Count && i <= 4; i++)
                    {
                        var tr = new Rectangle(x + (i - 1) * (thumbW + UiScale.I(6)), py + UiScale.I(20), thumbW, UiScale.I(48));
                        DrawImageOrPlaceholder(g, it.PreviewUrls[i], tr, it, true);
                    }
                }
            }

            // 按钮
            bool can = !_busy;
            Theme.FillRound(g, _openRect, UiScale.I(8), can ? Theme.Accent : Color.FromArgb(180, 220, 208));
            Icons.Draw(g, "play", new RectangleF(_openRect.X + UiScale.I(20), _openRect.Y + UiScale.I(10), UiScale.I(18), UiScale.I(18)), Color.White);
            Theme.UiText(g, _busy ? Lang.S("正在下载…") : Lang.S("预览并打开"), UiScale.UiFont(10f, FontStyle.Bold), Color.White,
                new Rectangle(_openRect.X + UiScale.I(46), _openRect.Y, _openRect.Width - UiScale.I(56), _openRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            bool dh = _hoverButton == 30;
            Theme.FillRound(g, _downloadRect, UiScale.I(7), dh ? Theme.Hover : Color.White);
            Theme.DrawRound(g, _downloadRect, UiScale.I(7), Theme.Line2, 1);
            Icons.Draw(g, "save", new RectangleF(_downloadRect.X + UiScale.I(14), _downloadRect.Y + UiScale.I(9), UiScale.I(16), UiScale.I(16)), Theme.Text);
            Theme.UiText(g, Lang.S("下载文件"), UiScale.UiFont(9f), Theme.Text,
                new Rectangle(_downloadRect.X + UiScale.I(36), _downloadRect.Y, _downloadRect.Width - UiScale.I(42), _downloadRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            bool sh = _hoverButton == 31;
            Theme.FillRound(g, _sourceRect, UiScale.I(7), sh ? Theme.Hover : Color.White);
            Theme.DrawRound(g, _sourceRect, UiScale.I(7), Theme.Line2, 1);
            Theme.UiText(g, Lang.S("查看来源页 ↗"), UiScale.UiFont(8.5f), Theme.Text, _sourceRect,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private void DrawCover(Graphics g, TemplateItem it, Rectangle r)
        {
            DrawCover(g, it, r, false);
        }

        private void DrawCover(Graphics g, TemplateItem it, Rectangle r, bool big)
        {
            Theme.FillRound(g, r, UiScale.I(7), Color.FromArgb(244, 246, 248));
            string url = big ? it.CoverUrl : it.CoverUrl;
            if (!string.IsNullOrEmpty(url) && _images.ContainsKey(url))
            {
                var img = _images[url];
                g.DrawImage(img, r);
                return;
            }
            if (!string.IsNullOrEmpty(url) && !_loading.Contains(url))
            {
                _loading.Add(url);
                LoadImage(url);
            }
            using (var b = new SolidBrush(Color.FromArgb(250, 251, 252))) g.FillRectangle(b, r);
            Color c = it.Kind == "DOC" ? Theme.Blue : (it.Kind == "XLS" ? Theme.AccentDark : Theme.Ink);
            Icons.Draw(g, it.Kind == "DOC" ? "doc" : (it.Kind == "XLS" ? "sheet" : "slide"),
                new RectangleF(r.X + r.Width / 2f - (big ? UiScale.I(24) : UiScale.I(14)), r.Y + r.Height / 2f - (big ? UiScale.I(24) : UiScale.I(14)),
                    big ? UiScale.I(48) : UiScale.I(28), big ? UiScale.I(48) : UiScale.I(28)), c);
            if (big)
                Theme.UiText(g, string.IsNullOrEmpty(url) ? Lang.S("暂无封面 · 下载后可在 NOVA 中预览") : Lang.S("封面加载中…"), UiScale.UiFont(8f), Theme.Muted,
                    new Rectangle(r.X, r.Bottom - UiScale.I(30), r.Width, UiScale.I(20)),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private void DrawImageOrPlaceholder(Graphics g, string url, Rectangle r, TemplateItem it, bool small)
        {
            Theme.FillRound(g, r, UiScale.I(5), Color.FromArgb(246, 247, 249));
            if (!string.IsNullOrEmpty(url) && _images.ContainsKey(url))
            {
                g.DrawImage(_images[url], r);
                return;
            }
            if (!string.IsNullOrEmpty(url) && !_loading.Contains(url))
            {
                _loading.Add(url);
                LoadImage(url);
            }
        }

        private void LoadImage(string url)
        {
            Task.Run(() =>
            {
                try
                {
                    byte[] bytes = Http.GetBytes(url);
                    if (bytes == null || bytes.Length < 100) return;
                    using (var ms = new MemoryStream(bytes))
                    {
                        var img = Image.FromStream(ms);
                        Ui(() =>
                        {
                            if (_closed) { try { img.Dispose(); } catch { } return; }
                            if (!_images.ContainsKey(url))
                            {
                                _images[url] = img;
                                _imageOrder.Add(url);
                                while (_imageOrder.Count > 48)
                                {
                                    string old = _imageOrder[0];
                                    _imageOrder.RemoveAt(0);
                                    if (old == url) continue;
                                    Image dead;
                                    if (_images.TryGetValue(old, out dead))
                                    {
                                        _images.Remove(old);
                                        try { dead.Dispose(); } catch { }
                                    }
                                }
                            }
                            else { try { img.Dispose(); } catch { } }
                            Invalidate();
                        });
                    }
                }
                catch { }
                finally { Ui(() => { _loading.Remove(url); }); }
            });
        }

        // ---------------- 交互 ----------------

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hb = -1, hr = -1;
            if (_closeRect.Contains(e.Location)) hb = 90;
            else if (_refreshRect.Contains(e.Location) && _tab != "DOM") hb = 20;
            else if (_openRect.Contains(e.Location)) hb = 30;
            else if (_downloadRect.Contains(e.Location)) hb = 31;
            else if (_sourceRect.Contains(e.Location)) hb = 32;
            else
            {
                for (int i = 0; i < 5; i++) if (_tabRects[i].Contains(e.Location)) hb = 10 + i;
            }

            if (_tab == "DOM")
            {
                for (int i = 0; i < 5; i++) if (_domRects[i].Contains(e.Location)) hr = 100 + i;
            }
            else if (_listCard.Contains(e.Location) && e.Y >= _listTop)
            {
                int idx = _offset + (e.Y - _listTop) / UiScale.I(RowH);
                if (idx >= _offset && idx < Math.Min(_items.Count, _offset + _visibleRows)) hr = idx;
            }

            if (hb != _hoverButton || hr != _hoverRow)
            {
                _hoverButton = hb;
                _hoverRow = hr;
                Cursor = (hb >= 0 || hr >= 0) ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverButton = -1;
            _hoverRow = -1;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            if (_closeRect.Contains(e.Location)) { Close(); return; }

            for (int i = 0; i < 5; i++)
            {
                if (_tabRects[i].Contains(e.Location))
                {
                    string[] keys = { "ALL", "PPT", "DOC", "XLS", "DOM" };
                    SelectTab(keys[i]);
                    return;
                }
            }

            if (_tab == "DOM")
            {
                for (int i = 0; i < 5; i++)
                {
                    if (_domRects[i].Contains(e.Location)) { OpenUrl(TemplateCatalog.Domestic[i].Url); return; }
                }
                return;
            }

            if (_refreshRect.Contains(e.Location)) { LoadRemoteAsync(); return; }
            if (Current != null)
            {
                if (_openRect.Contains(e.Location)) { StartDownload(true); return; }
                if (_downloadRect.Contains(e.Location)) { StartDownload(false); return; }
                if (_sourceRect.Contains(e.Location)) { OpenUrl(Current.SourceUrl); return; }
            }

            if (_listCard.Contains(e.Location) && e.Y >= _listTop)
            {
                int idx = _offset + (e.Y - _listTop) / UiScale.I(RowH);
                if (idx >= 0 && idx < Math.Min(_items.Count, _offset + _visibleRows))
                {
                    _selected = idx;
                    Invalidate();
                    if (e.Clicks >= 2) StartDownload(true);
                }
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if (_tab == "DOM" || _items.Count <= _visibleRows) return;
            int step = e.Delta > 0 ? -3 : 3;
            _offset = Math.Max(0, Math.Min(Math.Max(0, _items.Count - _visibleRows), _offset + step));
            Invalidate();
        }

        private void SearchKeyDown(object sender, KeyEventArgs e)
        {
            if (_tab == "DOM") return;
            if (e.KeyCode == Keys.Down || e.KeyCode == Keys.Up)
            {
                _selected = Math.Max(0, Math.Min(_items.Count - 1, _selected + (e.KeyCode == Keys.Down ? 1 : -1)));
                if (_selected >= _offset + _visibleRows) _offset = _selected - _visibleRows + 1;
                if (_selected < _offset) _offset = _selected;
                Invalidate();
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Enter)
            {
                StartDownload(true);
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Escape)
            {
                Close();
                e.SuppressKeyPress = true;
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape) { Close(); return true; }
            if (_tab != "DOM")
            {
                if (keyData == Keys.Down)
                {
                    _selected = Math.Min(_items.Count - 1, _selected + 1);
                    if (_selected >= _offset + _visibleRows) _offset = _selected - _visibleRows + 1;
                    Invalidate(); return true;
                }
                if (keyData == Keys.Up)
                {
                    _selected = Math.Max(0, _selected - 1);
                    if (_selected < _offset) _offset = _selected;
                    Invalidate(); return true;
                }
                if (keyData == Keys.Enter) { StartDownload(true); return true; }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void OpenUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return;
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
            catch (Exception ex) { _status = Lang.S("无法打开浏览器：") + ex.Message; _statusColor = Theme.Warn; Invalidate(); }
        }

        private void StartDownload(bool openAfter)
        {
            var it = Current;
            if (it == null || _busy) return;
            string cache = TemplateCatalog.CacheFileFor(it);
            if (File.Exists(cache) && new FileInfo(cache).Length > 4096)
            {
                try
                {
                    using (var fs = File.OpenRead(cache))
                    {
                        int a = fs.ReadByte(), b = fs.ReadByte();
                        if (a == 'P' && b == 'K') { FinishDownload(it, cache, openAfter); return; }
                    }
                }
                catch { }
                try { File.Delete(cache); } catch { }
            }

            _busy = true;
            _status = Lang.S("正在下载「") + it.Title + "」…";
            _statusColor = Theme.Text;
            Invalidate();

            Task.Run(() =>
            {
                try
                {
                    byte[] bytes = Http.GetBytes(it.DownloadUrl);
                    if (bytes == null || bytes.Length < 4096)
                        throw new Exception(Lang.S("下载内容为空或过小"));
                    if (!(bytes[0] == 'P' && bytes[1] == 'K'))
                        throw new Exception(Lang.S("返回内容不是有效的 Office ZIP 文件（可能被源站拦截）"));
                    string dir = Path.GetDirectoryName(cache);
                    if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                    File.WriteAllBytes(cache, bytes);
                    Ui(() =>
                    {
                        _busy = false;
                        _status = Lang.S("已下载 ") + (bytes.Length / 1024) + " KB · " + it.SourceName + " · " + it.KindLabel;
                        _statusColor = Theme.AccentDark;
                        Invalidate();
                        FinishDownload(it, cache, openAfter);
                    });
                }
                catch (Exception ex)
                {
                    Ui(() =>
                    {
                        _busy = false;
                        _status = Lang.S("下载失败：") + ex.Message;
                        _statusColor = Theme.Warn;
                        Invalidate();
                    });
                }
            });
        }

        private void FinishDownload(TemplateItem it, string cache, bool openAfter)
        {
            if (openAfter)
            {
                SelectedPath = cache;
                SelectedTitle = it.Title;
                OpenAfterDownload = true;
                DialogResult = DialogResult.OK;
                Close();
                return;
            }

            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = Lang.S("保存模板");
                dlg.FileName = it.FileName;
                dlg.Filter = it.Kind == "DOC" ? Lang.S("Word 文档 (*.docx)|*.docx") :
                    (it.Kind == "XLS" ? Lang.S("Excel 工作簿 (*.xlsx)|*.xlsx") : Lang.S("PowerPoint 演示文稿 (*.pptx)|*.pptx"));
                dlg.AddExtension = true;
                dlg.OverwritePrompt = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    File.Copy(cache, dlg.FileName, true);
                    string sidecar = Path.Combine(Path.GetDirectoryName(dlg.FileName),
                        Path.GetFileNameWithoutExtension(dlg.FileName) + ".来源与许可.txt");
                    File.WriteAllText(sidecar, TemplateCatalog.LicenseSidecarText(it), System.Text.Encoding.UTF8);
                    _status = Lang.S("已保存：") + dlg.FileName + Lang.S("（同目录已生成来源与许可说明）");
                    _statusColor = Theme.AccentDark;
                    Invalidate();
                }
                catch (Exception ex)
                {
                    _status = Lang.S("保存失败：") + ex.Message;
                    _statusColor = Theme.Warn;
                    Invalidate();
                }
            }
        }

        private void Ui(Action action)
        {
            if (_closed || IsDisposed) return;
            try
            {
                if (InvokeRequired) BeginInvoke(action);
                else action();
            }
            catch { }
        }
    }
}

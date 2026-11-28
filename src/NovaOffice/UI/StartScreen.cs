using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;
using NovaOffice.Core;

namespace NovaOffice.UI
{
    /// <summary>启动页：左侧纯黑品牌区 + 右侧新建卡片、AI 创作、模板库与最近文件。</summary>
    public class StartScreen : Control
    {
        private readonly List<RecentHit> _recentHits = new List<RecentHit>();
        private readonly Rectangle[] _cardRects = new Rectangle[7];
        private static readonly EditorKind[] CardKinds =
        {
            EditorKind.Doc, EditorKind.Sheet, EditorKind.Slide, EditorKind.Mail,
            EditorKind.Notes, EditorKind.Database, EditorKind.Publisher
        };
        private Rectangle _openRect;
        private Rectangle _aiRect;
        private Rectangle _templateRect;
        private int _hoverCard = -1;
        private int _hoverRecent = -1;
        private bool _hoverOpen;
        private bool _hoverAi;
        private bool _hoverTemplate;
        private List<string> _recent = new List<string>();

        public event Action<EditorKind> NewRequested;
        public event Action OpenRequested;
        public event Action AiRequested;
        public event Action TemplateRequested;
        public event Action<string> RecentOpen;

        private class RecentHit
        {
            public Rectangle Rect;
            public string Path;
        }

        public StartScreen()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Paper;
        }

        public void ReloadRecent()
        {
            _recent = RecentFiles.Get();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Theme.Paper);

            int leftW = Math.Min(UiScale.I(372), 438);
            int w = Width, h = Height;

            // ---------- 左侧品牌区 ----------
            using (var b = new SolidBrush(Theme.Ink)) g.FillRectangle(b, 0, 0, leftW, h);
            using (var pen = new Pen(Color.FromArgb(255, 24, 27, 32)))
            {
                for (int x = UiScale.I(36); x < leftW; x += UiScale.I(44)) g.DrawLine(pen, x, 0, x, h);
                for (int y = UiScale.I(44); y < h; y += UiScale.I(44)) g.DrawLine(pen, 0, y, leftW, y);
            }
            using (var pen = new Pen(Color.FromArgb(255, 0, 208, 156), UiScale.F(3)))
            {
                var pts = new PointF[] {
                    new PointF(UiScale.F(52), UiScale.F(236)),
                    new PointF(UiScale.F(52), UiScale.F(150)),
                    new PointF(UiScale.F(112), UiScale.F(236)),
                    new PointF(UiScale.F(112), UiScale.F(150)) };
                g.DrawLines(pen, pts);
            }
            using (var b = new SolidBrush(Color.FromArgb(255, 240, 243, 246)))
            using (var f = new Font("Segoe UI", UiScale.F(30), FontStyle.Bold, GraphicsUnit.Point))
            {
                g.DrawString("NOVA", f, b, UiScale.F(46), UiScale.F(60));
                g.DrawString("OFFICE", f, b, UiScale.F(46), UiScale.F(100));
            }
            Theme.UiText(g, Lang.S("桌面办公套件 · 手绘界面"), UiScale.UiFont(9.5f), Color.FromArgb(255, 138, 146, 156),
                new Rectangle(UiScale.I(48), UiScale.I(288), leftW - UiScale.I(80), UiScale.I(22)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("文字 · 表格 · 演示 · 邮件 · 笔记 · 数据库 · 出版物"), UiScale.UiFont(9f), Color.FromArgb(255, 90, 98, 108),
                new Rectangle(UiScale.I(48), UiScale.I(316), leftW - UiScale.I(80), UiScale.I(40)),
                TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.WordBreak);

            Theme.UiText(g, Lang.S("GDI+ 全自绘 UI"), UiScale.NumFont(8f), Color.FromArgb(255, 0, 208, 156),
                new Rectangle(UiScale.I(48), h - UiScale.I(86), leftW - UiScale.I(80), UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, "v" + AppInfo.Version + "  ·  Windows / .NET Framework 4.8", UiScale.UiFont(8f), Color.FromArgb(255, 96, 104, 114),
                new Rectangle(UiScale.I(48), h - UiScale.I(62), leftW - UiScale.I(80), UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            // ---------- 右侧内容 ----------
            int contentX = leftW + UiScale.I(48);
            int contentW = w - contentX - UiScale.I(48);
            Theme.UiText(g, Lang.S("开始"), UiScale.UiFont(20f, FontStyle.Bold), Theme.Text,
                new Rectangle(contentX, UiScale.I(48), UiScale.I(300), UiScale.I(40)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            Theme.UiText(g, Lang.S("新建文档、调用命令，或从在线模板库挑选一个现成版式。"), UiScale.UiFont(9.5f), Theme.Muted,
                new Rectangle(contentX, UiScale.I(86), contentW, UiScale.I(24)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            string[] titles = { Lang.S("文字文档"), Lang.S("电子表格"), Lang.S("演示文稿"), Lang.S("邮件"),
                Lang.S("笔记"), Lang.S("数据库"), Lang.S("出版物") };
            string[] descs = { Lang.S("写报告 / 排版 / DOCX"), Lang.S("数据 / 公式 / XLSX"), Lang.S("幻灯片 / 放映 / PPTX"),
                Lang.S("收发邮件 / 附件"), Lang.S("多页富文本笔记"), Lang.S("多表 / 记录 / CSV"), Lang.S("海报 / 画册排版") };
            string[] icons = { "doc", "sheet", "slide", "send", "note", "db", "pub" };
            EditorKind[] kinds = { EditorKind.Doc, EditorKind.Sheet, EditorKind.Slide, EditorKind.Mail,
                EditorKind.Notes, EditorKind.Database, EditorKind.Publisher };

            int gap = UiScale.I(12);
            int cardW = Math.Min(UiScale.I(220), (contentW - gap * 3) / 4);
            int cardH = UiScale.I(108);
            int cardY = UiScale.I(126);
            int cardInset = UiScale.I(14);
            bool narrowCard = cardW < 210;
            int iconBox = narrowCard ? 32 : Math.Min(UiScale.I(36), 40);
            int iconSize = narrowCard ? 24 : Math.Min(UiScale.I(20), 26);
            int titleX = cardInset + iconBox + UiScale.I(8);
            int textW = cardW - titleX - UiScale.I(10);
            float titlePt = narrowCard ? 10.2f : 11f;
            float descPt = narrowCard ? 7.4f : 8f;
            for (int i = 0; i < 7; i++)
            {
                int row = i < 4 ? 0 : 1;
                int col = i < 4 ? i : i - 4;
                int cx = contentX + col * (cardW + gap);
                int cy = cardY + row * (cardH + gap);
                var rect = new Rectangle(cx, cy, cardW, cardH);
                _cardRects[i] = rect;

                if (_hoverCard == i)
                {
                    Theme.Shadow(g, rect, UiScale.I(10), UiScale.I(6), UiScale.I(36));
                    Theme.FillRound(g, rect, UiScale.I(10), Color.White);
                    Theme.DrawRound(g, rect, UiScale.I(10), Theme.Accent, 1.2f);
                }
                else
                {
                    Theme.FillRound(g, rect, UiScale.I(10), Color.White);
                    Theme.DrawRound(g, rect, UiScale.I(10), Theme.Line, 1);
                }

                var iconBg = new Rectangle(cx + cardInset, cy + cardInset, iconBox, iconBox);
                Theme.FillRound(g, iconBg, UiScale.I(8), _hoverCard == i ? Theme.AccentSoft : Color.FromArgb(246, 247, 249));
                Icons.Draw(g, icons[i], new RectangleF(iconBg.X + (iconBox - iconSize) / 2f, iconBg.Y + (iconBox - iconSize) / 2f, iconSize, iconSize),
                    _hoverCard == i ? Theme.AccentDark : Theme.Ink);

                Theme.UiText(g, titles[i], UiScale.UiFont(titlePt, FontStyle.Bold), Theme.Text,
                    new Rectangle(cx + titleX, cy + UiScale.I(16), textW, UiScale.I(22)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                Theme.UiText(g, descs[i], UiScale.UiFont(descPt), Theme.Muted,
                    new Rectangle(cx + titleX, cy + UiScale.I(37), textW, UiScale.I(36)),
                    TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.WordBreak);
                Theme.UiText(g, descs[i].Length > 0 ? (i < 3 ? Lang.S("Office 格式") : Lang.S("NOVA 原生")) : "", UiScale.UiFont(7.5f), _hoverCard == i ? Theme.AccentDark : Theme.Muted,
                    new Rectangle(cx + UiScale.I(14), cy + cardH - UiScale.I(24), cardW - UiScale.I(32), UiScale.I(16)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                Icons.Draw(g, "next", new RectangleF(cx + cardW - UiScale.I(26), cy + cardH - UiScale.I(22), UiScale.I(13), UiScale.I(13)),
                    _hoverCard == i ? Theme.AccentDark : Theme.Muted);
            }

            int by = cardY + cardH * 2 + gap + UiScale.I(10);
            int bw = Math.Min(UiScale.I(166), (contentW - UiScale.I(28)) / 3);
            _openRect = new Rectangle(contentX, by, bw, UiScale.I(38));
            Theme.FillRound(g, _openRect, UiScale.I(8), _hoverOpen ? Theme.Ink2 : Theme.Ink);
            Icons.Draw(g, "open", new RectangleF(_openRect.X + UiScale.I(14), _openRect.Y + UiScale.I(10), UiScale.I(18), UiScale.I(18)), Color.White);
            Theme.UiText(g, Lang.S("打开本地文件"), UiScale.UiFont(9f), Color.White,
                new Rectangle(_openRect.X + UiScale.I(38), _openRect.Y, _openRect.Width - UiScale.I(42), _openRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            _aiRect = new Rectangle(_openRect.Right + UiScale.I(10), by, bw, UiScale.I(38));
            Theme.FillRound(g, _aiRect, UiScale.I(8), _hoverAi ? Theme.Accent : Theme.AccentSoft);
            Theme.DrawRound(g, _aiRect, UiScale.I(8), Theme.Accent, 1);
            Icons.Draw(g, "spark", new RectangleF(_aiRect.X + UiScale.I(13), _aiRect.Y + UiScale.I(10), UiScale.I(18), UiScale.I(18)),
                _hoverAi ? Color.White : Theme.AccentDark);
            Theme.UiText(g, Lang.S("AI 创作"), UiScale.UiFont(10f, FontStyle.Bold), _hoverAi ? Color.White : Theme.AccentDark,
                new Rectangle(_aiRect.X + UiScale.I(36), _aiRect.Y, _aiRect.Width - UiScale.I(40), _aiRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            _templateRect = new Rectangle(_aiRect.Right + UiScale.I(10), by, bw, UiScale.I(38));
            Theme.FillRound(g, _templateRect, UiScale.I(8), _hoverTemplate ? Theme.Ink2 : Color.White);
            Theme.DrawRound(g, _templateRect, UiScale.I(8), _hoverTemplate ? Theme.Accent : Theme.Line2, 1);
            Icons.Draw(g, "grid", new RectangleF(_templateRect.X + UiScale.I(13), _templateRect.Y + UiScale.I(10), UiScale.I(18), UiScale.I(18)),
                _hoverTemplate ? Theme.Accent : Theme.Ink);
            Theme.UiText(g, Lang.S("模板库"), UiScale.UiFont(10f, FontStyle.Bold), _hoverTemplate ? Color.White : Theme.Text,
                new Rectangle(_templateRect.X + UiScale.I(36), _templateRect.Y, _templateRect.Width - UiScale.I(40), _templateRect.Height),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            Theme.UiText(g, Lang.S("在线预览 PPTX / DOCX / XLSX 模板，下载后可立即在 NOVA 中编辑。"), UiScale.UiFont(8.5f), Theme.Muted,
                new Rectangle(contentX, by + UiScale.I(48), contentW, UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

            // 最近使用
            int recentY = by + UiScale.I(88);
            Theme.UiText(g, Lang.S("最近使用"), UiScale.UiFont(11f, FontStyle.Bold), Theme.Text,
                new Rectangle(contentX, recentY, UiScale.I(200), UiScale.I(24)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            using (var pen = new Pen(Theme.Line)) g.DrawLine(pen, contentX + UiScale.I(68), recentY + UiScale.I(12), contentX + contentW, recentY + UiScale.I(12));

            _recentHits.Clear();
            int rowY = recentY + UiScale.I(32);
            int rowH = UiScale.I(38);
            int maxRows = Math.Max(1, (h - rowY - UiScale.I(36)) / rowH);
            if (_recent.Count == 0)
            {
                Theme.UiText(g, Lang.S("暂无最近文件 —— 新建、AI 创作或模板库都能立刻开始。"), UiScale.UiFont(9f), Theme.Muted,
                    new Rectangle(contentX, rowY + UiScale.I(6), contentW, UiScale.I(26)),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            }
            else
            {
                for (int i = 0; i < _recent.Count && i < maxRows; i++)
                {
                    string path = _recent[i];
                    var row = new Rectangle(contentX, rowY, contentW, rowH);
                    if (_hoverRecent == i) Theme.FillRound(g, row, UiScale.I(6), Color.White);
                    _recentHits.Add(new RecentHit { Rect = row, Path = path });

                    string ext = Path.GetExtension(path).ToLowerInvariant();
                    string icon = ext == ".xlsx" || ext == ".xls" || ext == ".nvxls" || ext == ".csv" ? "sheet"
                        : (ext == ".pptx" || ext == ".ppt" || ext == ".nvppt" ? "slide"
                        : (ext == ".eml" ? "send" : (ext == ".nvnb" ? "note" : (ext == ".nvdb" ? "db" : (ext == ".nvpub" ? "pub" : "doc")))));
                    Icons.Draw(g, icon, new RectangleF(row.X + UiScale.I(8), row.Y + UiScale.I(10), UiScale.I(18), UiScale.I(18)), Theme.Muted);

                    string name = Path.GetFileName(path);
                    string dir = Path.GetDirectoryName(path) ?? "";
                    Theme.UiText(g, Theme.Ellipsis(g, name, UiScale.UiFont(9.5f), contentW - UiScale.I(220)), UiScale.UiFont(9.5f), Theme.Text,
                        new Rectangle(row.X + UiScale.I(36), row.Y + UiScale.I(3), contentW - UiScale.I(220), UiScale.I(18)),
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    Theme.UiText(g, Theme.Ellipsis(g, dir, UiScale.UiFont(8f), contentW - UiScale.I(230)), UiScale.UiFont(8f), Theme.Muted,
                        new Rectangle(row.X + UiScale.I(36), row.Y + UiScale.I(19), contentW - UiScale.I(220), UiScale.I(16)),
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    Icons.Draw(g, "next", new RectangleF(row.Right - UiScale.I(26), row.Y + UiScale.I(12), UiScale.I(14), UiScale.I(14)), Theme.Muted);
                    rowY += rowH + UiScale.I(2);
                }
            }

            Theme.UiText(g, Lang.S("Ctrl+K 快捷命令   ·   Ctrl+Shift+T 模板库   ·   拖拽文件到窗口也可打开"), UiScale.UiFont(8f), Theme.Muted,
                new Rectangle(contentX, h - UiScale.I(34), contentW, UiScale.I(20)),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int card = -1;
            for (int i = 0; i < 7; i++) if (_cardRects[i].Contains(e.Location)) card = i;
            int recent = -1;
            for (int i = 0; i < _recentHits.Count; i++) if (_recentHits[i].Rect.Contains(e.Location)) recent = i;
            bool open = _openRect.Contains(e.Location);
            bool ai = _aiRect.Contains(e.Location);
            bool tpl = _templateRect.Contains(e.Location);

            if (card != _hoverCard || recent != _hoverRecent || open != _hoverOpen || ai != _hoverAi || tpl != _hoverTemplate)
            {
                _hoverCard = card; _hoverRecent = recent; _hoverOpen = open; _hoverAi = ai; _hoverTemplate = tpl;
                Cursor = (card >= 0 || recent >= 0 || open || ai || tpl) ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverCard = -1; _hoverRecent = -1; _hoverOpen = false; _hoverAi = false; _hoverTemplate = false;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            for (int i = 0; i < 7; i++)
            {
                if (_cardRects[i].Contains(e.Location))
                {
                    if (NewRequested != null) NewRequested(CardKinds[i]);
                    return;
                }
            }
            if (_openRect.Contains(e.Location))
            {
                if (OpenRequested != null) OpenRequested();
                return;
            }
            if (_aiRect.Contains(e.Location))
            {
                if (AiRequested != null) AiRequested();
                return;
            }
            if (_templateRect.Contains(e.Location))
            {
                if (TemplateRequested != null) TemplateRequested();
                return;
            }
            for (int i = 0; i < _recentHits.Count; i++)
            {
                if (_recentHits[i].Rect.Contains(e.Location))
                {
                    if (RecentOpen != null) RecentOpen(_recentHits[i].Path);
                    return;
                }
            }
        }
    }
}

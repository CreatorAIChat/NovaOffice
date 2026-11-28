using System;
using System.Collections.Generic;
using System.Drawing;

namespace NovaOffice.Slide
{
    public enum ShKind { Text, Rect, Ellipse, Line, Image, Chart, SmartArt, Table }
    public enum PptChartKind { Column, Bar, Line, Pie, Area }
    public enum SmartLayoutKind { List, Process, Cycle, Hierarchy }
    public enum ShAlign { Left, Center, Right }
    public enum SlideTransition { None, Fade, Push, Wipe }
    public enum AnimEffect { None, Fade, FlyLeft, FlyUp, Zoom }

    public class SlideAnim
    {
        public int Element;
        public AnimEffect Effect = AnimEffect.Fade;
        public int DelayMs = 0;
        public int DurationMs = 600;
        public string Description
        {
            get
            {
                string name;
                switch (Effect)
                {
                    case AnimEffect.FlyLeft: name = "左侧飞入"; break;
                    case AnimEffect.FlyUp: name = "底部飞入"; break;
                    case AnimEffect.Zoom: name = "缩放进入"; break;
                    case AnimEffect.None: name = "无"; break;
                    default: name = "淡入"; break;
                }
                return name + "  ·  " + DelayMs + "ms / " + DurationMs + "ms";
            }
        }
    }

    public class ShEle
    {
        public ShKind Kind = ShKind.Text;
        public float X = 80, Y = 60, W = 400, H = 100;
        public string Text = "";
        public float FontSize = 32;
        public bool Bold, Italic;
        public Color Color = Color.FromArgb(24, 26, 30);
        public Color Fill = Color.Transparent;
        public Color Line = Color.Transparent;
        public ShAlign Align = ShAlign.Left;
        public byte[] ImageData;
        public string ImageExt = "png";
        public string ImageName = "图片";
        public PptChartKind ChartKind = PptChartKind.Column;
        public readonly List<string> ChartCats = new List<string>();
        public readonly List<double> ChartVals = new List<double>();
        public string ChartTitle = "NOVA 图表";
        public string ChartSeriesName = "数值";
        public bool ChartLegend = true;
        public SmartLayoutKind SmartLayout = SmartLayoutKind.List;
        public readonly List<string> SmartItems = new List<string>();
        public Color SmartAccent = Color.FromArgb(0, 208, 156);
        public int TableRows = 3;
        public int TableCols = 3;
        public readonly List<string> TableCells = new List<string>();
        public readonly List<float> TableColWidths = new List<float>();
        public readonly List<float> TableRowHeights = new List<float>();
        public Color TableHeaderFill = Color.FromArgb(240, 243, 247);
        public float CropLeft, CropTop, CropRight, CropBottom;
        public bool FlipH, FlipV;
        public int Brightness, Contrast, Transparency;
        public bool Grayscale, Shadow;
        public int BorderWidth;
        public Color BorderColor = Color.White;
        public string Placeholder = "";

        public string TableCell(int row, int col)
        {
            int i = row * TableCols + col;
            if (row < 0 || col < 0 || row >= TableRows || col >= TableCols || i >= TableCells.Count) return "";
            return TableCells[i];
        }

        public void SetTableCell(int row, int col, string text)
        {
            if (row < 0 || col < 0 || row >= TableRows || col >= TableCols) return;
            EnsureTable();
            TableCells[row * TableCols + col] = text ?? "";
        }

        public void EnsureTable()
        {
            if (TableRows < 1) TableRows = 1;
            if (TableCols < 1) TableCols = 1;
            while (TableCells.Count < TableRows * TableCols) TableCells.Add("");
            while (TableCells.Count > TableRows * TableCols) TableCells.RemoveAt(TableCells.Count - 1);
            while (TableColWidths.Count < TableCols) TableColWidths.Add(W / TableCols);
            while (TableColWidths.Count > TableCols) TableColWidths.RemoveAt(TableColWidths.Count - 1);
            while (TableRowHeights.Count < TableRows) TableRowHeights.Add(H / TableRows);
            while (TableRowHeights.Count > TableRows) TableRowHeights.RemoveAt(TableRowHeights.Count - 1);
        }


        public ShEle Clone()
        {
            var e = new ShEle
            {
                Kind = Kind, X = X, Y = Y, W = W, H = H, Text = Text,
                FontSize = FontSize, Bold = Bold, Italic = Italic,
                Color = Color, Fill = Fill, Line = Line, Align = Align,
                ImageData = ImageData == null ? null : (byte[])ImageData.Clone(),
                ImageExt = ImageExt, ImageName = ImageName,
                ChartKind = ChartKind, ChartTitle = ChartTitle, ChartSeriesName = ChartSeriesName, ChartLegend = ChartLegend,
                SmartLayout = SmartLayout, SmartAccent = SmartAccent, Placeholder = Placeholder,
                CropLeft = CropLeft, CropTop = CropTop, CropRight = CropRight, CropBottom = CropBottom,
                FlipH = FlipH, FlipV = FlipV,
                Brightness = Brightness, Contrast = Contrast, Transparency = Transparency,
                Grayscale = Grayscale, Shadow = Shadow, BorderWidth = BorderWidth, BorderColor = BorderColor,
                TableRows = TableRows, TableCols = TableCols, TableHeaderFill = TableHeaderFill
            };
            e.ChartCats.AddRange(ChartCats);
            e.ChartVals.AddRange(ChartVals);
            e.SmartItems.AddRange(SmartItems);
            e.TableCells.AddRange(TableCells);
            e.TableColWidths.AddRange(TableColWidths);
            e.TableRowHeights.AddRange(TableRowHeights);
            return e;
        }
    }

    public class SlidePage
    {
        public Color Bg = Color.White;
        public List<ShEle> Elements = new List<ShEle>();
        public SlideTransition Transition = SlideTransition.None;
        public string Notes = "";
        public readonly List<SlideAnim> Animations = new List<SlideAnim>();

        public SlidePage Clone()
        {
            var p = new SlidePage { Bg = Bg, Transition = Transition, Notes = Notes };
            foreach (var e in Elements) p.Elements.Add(e.Clone());
            foreach (var a in Animations)
                p.Animations.Add(new SlideAnim { Element = a.Element, Effect = a.Effect, DelayMs = a.DelayMs, DurationMs = a.DurationMs });
            return p;
        }
    }

    public class MasterPlaceholder
    {
        public string Type = "title"; // title / body / footer / slideNumber
        public float X, Y, W, H;
        public float FontSize = 32;
        public bool Bold;
        public Color Color = Color.FromArgb(24, 26, 30);
        public Color Fill = Color.Transparent;

        public MasterPlaceholder Clone()
        {
            return new MasterPlaceholder { Type = Type, X = X, Y = Y, W = W, H = H, FontSize = FontSize, Bold = Bold, Color = Color, Fill = Fill };
        }
    }

    public class SlideMaster
    {
        public Color Bg = Color.White;
        public readonly List<MasterPlaceholder> Placeholders = new List<MasterPlaceholder>();

        public static SlideMaster CreateDefault()
        {
            var m = new SlideMaster();
            m.Placeholders.Add(new MasterPlaceholder { Type = "title", X = 96, Y = 210, W = 1088, H = 130, FontSize = 54, Bold = true });
            m.Placeholders.Add(new MasterPlaceholder { Type = "body", X = 100, Y = 360, W = 1080, H = 260, FontSize = 22, Color = Color.FromArgb(90, 96, 106) });
            m.Placeholders.Add(new MasterPlaceholder { Type = "footer", X = 96, Y = 650, W = 700, H = 36, FontSize = 14, Color = Color.FromArgb(120, 126, 136) });
            m.Placeholders.Add(new MasterPlaceholder { Type = "slideNumber", X = 1100, Y = 650, W = 84, H = 36, FontSize = 14, Color = Color.FromArgb(120, 126, 136) });
            return m;
        }

        public MasterPlaceholder Find(string type)
        {
            foreach (var p in Placeholders) if (string.Equals(p.Type, type, StringComparison.OrdinalIgnoreCase)) return p;
            return null;
        }

        public SlideMaster Clone()
        {
            var m = new SlideMaster { Bg = Bg };
            foreach (var p in Placeholders) m.Placeholders.Add(p.Clone());
            return m;
        }
    }

    public class Deck
    {
        public const int SlideW = 1280;
        public const int SlideH = 720;
        public List<SlidePage> Pages = new List<SlidePage>();
        public SlideMaster Master = SlideMaster.CreateDefault();
        public int Active = 0;

        public static Deck CreateEmpty()
        {
            var d = new Deck();
            var p = new SlidePage { Bg = Color.White };
            var title = new ShEle
            {
                Kind = ShKind.Text,
                X = 96, Y = 210, W = 1088, H = 130,
                Text = "在这里输入标题",
                FontSize = 54, Bold = true, Color = Color.FromArgb(18, 20, 24), Align = ShAlign.Left
            };
            var sub = new ShEle
            {
                Kind = ShKind.Text,
                X = 100, Y = 360, W = 900, H = 60,
                Text = "NOVA Office · 手绘演示文稿",
                FontSize = 22, Color = Color.FromArgb(120, 126, 136), Align = ShAlign.Left
            };
            var bar = new ShEle
            {
                Kind = ShKind.Rect,
                X = 98, Y = 338, W = 120, H = 5,
                Fill = Color.FromArgb(0, 208, 156), Line = Color.Transparent
            };
            p.Elements.Add(title);
            p.Elements.Add(sub);
            p.Elements.Add(bar);
            d.Pages.Add(p);
            d.Active = 0;
            return d;
        }

        public SlidePage Current
        {
            get
            {
                if (Pages.Count == 0) Pages.Add(new SlidePage());
                Active = Math.Max(0, Math.Min(Pages.Count - 1, Active));
                return Pages[Active];
            }
        }
    }
}

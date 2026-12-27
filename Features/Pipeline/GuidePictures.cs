using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The pictures of Guided mode: a small before and after for each ready-made option (listed in GuidePictures.List.cs),
    // and a line icon for each topic, step and start. All vector drawings, sharp at any size; WPF on Windows 7 has no SVG.
    public static partial class GuidePictures
    {
        const double FontSize = 10;
        const double RowHeight = 15;
        const double ChartWidth = 66;
        const double ChartHeight = 45;

        static readonly Typeface Plain = new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        static readonly Typeface Bold = new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);
        static readonly Brush Ink = Solid("#455A64");
        static readonly Brush Quiet = Solid("#78909C");
        static readonly Brush Accent = Solid("#1E88E5");
        static readonly Pen Edge = Line("#B0BEC5", 1);
        static readonly Pen Strike = Line("#E57373", 1);
        static readonly Pen Arrow = Line("#78909C", 1.4);
        static readonly Pen TodayEdge = Line("#1E88E5", 2);

        static readonly Dictionary<string, string> Texts = Read();
        static readonly Dictionary<string, ImageSource> Images = new Dictionary<string, ImageSource>();
        static readonly Dictionary<string, Geometry> Icons = new Dictionary<string, Geometry>();

        // How a cell looks: the letter before its colon in the list.
        sealed class Look
        {
            public Brush Fill = Brushes.White;
            public Brush Text = Ink;
            public bool Bold;
            public bool Box = true;
            public bool Gone;
        }

        static readonly Look Usual = new Look();
        static readonly Dictionary<char, Look> Looks = new Dictionary<char, Look>
        {
            { 'g', Tint("#C8E6C9", "#1B5E20") },
            { 'r', Tint("#FFCDD2", "#B71C1C") },
            { 'y', Tint("#FFF59D", "#5D4037") },
            { 'o', Tint("#FFCC80", "#5D4037") },
            { 'b', Tint("#BBDEFB", "#0D47A1") },
            { 'p', Tint("#E1BEE7", "#4A148C") },
            { 's', Tint("#E4E9EC", "#455A64") },
            { 'R', Tint("#FFFFFF", "#D32F2F") },
            { 'h', new Look { Fill = Solid("#CFD8DC"), Bold = true } },
            { 'B', new Look { Bold = true } },
            { 'c', new Look() },
            { 'H', new Look { Fill = Solid("#0070C0"), Text = Brushes.White, Bold = true } },
            { 'G', new Look { Fill = Solid("#00803C"), Text = Brushes.White, Bold = true } },
            { 'D', new Look { Fill = Solid("#404040"), Text = Brushes.White, Bold = true } },
            { 'n', new Look { Fill = null, Text = Quiet, Box = false } },
            { 'x', new Look { Fill = Solid("#F5F5F5"), Text = Solid("#9E9E9E"), Gone = true } }
        };

        static Look Tint(string fill, string text)
        {
            return new Look { Fill = Solid(fill), Text = Solid(text) };
        }

        static Brush Solid(string color)
        {
            var brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(color));
            brush.Freeze();
            return brush;
        }

        static Pen Line(string color, double width)
        {
            var pen = new Pen(Solid(color), width) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round, LineJoin = PenLineJoin.Round };
            pen.Freeze();
            return pen;
        }

        static Dictionary<string, string> Read()
        {
            var texts = new Dictionary<string, string>();
            foreach (var line in List.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                int at = line.IndexOf(" = ", StringComparison.Ordinal);
                if (at > 0)
                    texts.Add(line.Substring(0, at).Trim(), line.Substring(at + 3));
            }
            return texts;
        }

        public static bool Has(string id)
        {
            return Texts.ContainsKey(id);
        }

        // The names in the list, to check that each one still belongs to an option.
        public static ICollection<string> Names
        {
            get { return Texts.Keys; }
        }

        // The picture of an option, never larger than drawn. Null when it has none.
        public static Image Create(string id, double height)
        {
            ImageSource source;
            if (!Images.TryGetValue(id, out source))
            {
                string text;
                if (!Texts.TryGetValue(id, out text))
                    return null;
                source = Images[id] = Draw(text);
            }
            return new Image
            {
                Source = source,
                Height = Math.Min(height, source.Height),
                Stretch = Stretch.Uniform,
                StretchDirection = StretchDirection.DownOnly,
                HorizontalAlignment = HorizontalAlignment.Left,
                VerticalAlignment = VerticalAlignment.Center,
                UseLayoutRounding = true,
                IsHitTestVisible = false
            };
        }

        // ---------- drawing ----------

        // One table, calendar strip or chart of a picture, measured first and drawn later.
        sealed class Part
        {
            public double Width;
            public double Height;
            public Action<DrawingContext, double, double> Draw;
        }

        // " > " is an arrow, " & " a space between two parts.
        static ImageSource Draw(string text)
        {
            var parts = new List<Part>();
            string[] sides = text.Split(new[] { " > " }, StringSplitOptions.None);
            for (var i = 0; i < sides.Length; i++)
            {
                if (i > 0)
                    parts.Add(new Part { Width = 22, Height = 8, Draw = DrawArrow });
                string[] here = sides[i].Split(new[] { " & " }, StringSplitOptions.None);
                for (var j = 0; j < here.Length; j++)
                {
                    if (j > 0)
                        parts.Add(new Part { Width = 8, Draw = (dc, x, y) => { } });
                    parts.Add(here[j][0] == '@' ? Chart(here[j].Substring(1)) : here[j][0] == '~' ? Calendar(here[j].Substring(1)) : Table(here[j]));
                }
            }
            double width = 1, height = 0;
            foreach (var part in parts)
            {
                width += part.Width;
                height = Math.Max(height, part.Height);
            }
            var group = new DrawingGroup();
            using (var dc = group.Open())
            {
                // Keeps the lines on whole pixels: a drawing is as large as what is in it.
                dc.DrawRectangle(Brushes.Transparent, null, new Rect(0, 0, Math.Ceiling(width), Math.Ceiling(height + 1)));
                double x = 0.5;
                foreach (var part in parts)
                {
                    part.Draw(dc, x, Math.Floor((height - part.Height) / 2) + 0.5);
                    x += part.Width;
                }
            }
            group.Freeze();
            var image = new DrawingImage(group);
            image.Freeze();
            return image;
        }

        static void DrawArrow(DrawingContext dc, double x, double y)
        {
            dc.DrawLine(Arrow, new Point(x + 4, y + 4), new Point(x + 17, y + 4));
            dc.DrawLine(Arrow, new Point(x + 13, y), new Point(x + 17, y + 4));
            dc.DrawLine(Arrow, new Point(x + 13, y + 8), new Point(x + 17, y + 4));
        }

        static FormattedText Words(string text, Look look)
        {
            return new FormattedText(text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, look.Bold ? Bold : Plain, FontSize, look.Text, 1.0);
        }

        // Rows with " / " between them and cells with |; "A=" and "B=" put the letter of the file next to it.
        static Part Table(string text)
        {
            string file = null;
            if (text.StartsWith("A=", StringComparison.Ordinal) || text.StartsWith("B=", StringComparison.Ordinal))
            {
                file = text.Substring(0, 1);
                text = text.Substring(2);
            }
            var looks = new List<Look[]>();
            var words = new List<FormattedText[]>();
            var center = new List<bool[]>();
            var widths = new List<double>();
            var heights = new List<double>();
            foreach (var row in text.Split(new[] { " / " }, StringSplitOptions.None))
            {
                string[] cells = row.Split('|');
                var rowLooks = new Look[cells.Length];
                var rowWords = new FormattedText[cells.Length];
                var rowCenter = new bool[cells.Length];
                double tall = RowHeight;
                for (var i = 0; i < cells.Length; i++)
                {
                    string cell = cells[i];
                    Look look = Usual;
                    if (cell.Length > 1 && cell[1] == ':' && Looks.TryGetValue(cell[0], out look))
                    {
                        rowCenter[i] = cell[0] == 'c' || cell[0] == 'n';
                        cell = cell.Substring(2);
                    }
                    else
                        look = Usual;
                    rowLooks[i] = look;
                    rowWords[i] = Words(cell.Replace('\u00B6', '\n'), look);
                    if (widths.Count == i)
                        widths.Add(look.Box ? 16 : 0);
                    widths[i] = Math.Max(widths[i], Math.Ceiling(rowWords[i].Width) + (look.Box ? 7 : 5));
                    if (cell.IndexOf('\u00B6') >= 0)
                        tall = Math.Max(tall, Math.Ceiling(rowWords[i].Height) + 2);
                }
                looks.Add(rowLooks);
                words.Add(rowWords);
                center.Add(rowCenter);
                heights.Add(tall);
            }
            double left = file == null ? 0 : 11;
            var part = new Part { Width = left, Height = 0 };
            widths.ForEach(w => part.Width += w);
            heights.ForEach(h => part.Height += h);
            part.Draw = (dc, x, y) =>
            {
                if (file != null)
                    dc.DrawText(new FormattedText(file, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, Bold, 11, Accent, 1.0), new Point(x, y));
                for (var r = 0; r < looks.Count; r++)
                {
                    double at = x + left;
                    for (var i = 0; i < looks[r].Length; i++)
                    {
                        var look = looks[r][i];
                        if (look.Box)
                            dc.DrawRectangle(look.Fill, Edge, new Rect(at, y, widths[i], heights[r]));
                        double shift = center[r][i] ? Math.Floor((widths[i] - words[r][i].Width) / 2) : 4;
                        dc.DrawText(words[r][i], new Point(at + shift, y + Math.Floor((heights[r] - words[r][i].Height) / 2)));
                        if (look.Gone)
                            dc.DrawLine(Strike, new Point(at, y + 8), new Point(at + widths[i], y + 8));
                        at += widths[i];
                    }
                    y += heights[r];
                }
            };
            return part;
        }

        // Days in a row: # is a day that counts, T today, O today when it counts too, | a gap between weeks.
        static Part Calendar(string days)
        {
            const double day = 9;
            double width = 0;
            double today = 0;
            foreach (var c in days)
            {
                if (c == 'T' || c == 'O')
                    today = width + day / 2;
                width += c == '|' ? 5 : day;
            }
            var label = Words("today", Looks['b']);
            return new Part
            {
                Width = width + 1,
                Height = 32,
                Draw = (dc, x, y) =>
                {
                    double at = x;
                    foreach (var c in days)
                    {
                        if (c != '|')
                            dc.DrawRectangle(c == '#' || c == 'O' ? Looks['g'].Fill : Brushes.White, Edge, new Rect(at, y, day, 16));
                        at += c == '|' ? 5 : day;
                    }
                    dc.DrawRectangle(null, TodayEdge, new Rect(x + today - day / 2, y, day, 16));
                    dc.DrawText(label, new Point(x + Math.Max(0, Math.Min(width - label.Width, today - label.Width / 2)), y + 18));
                }
            };
        }

        // Shapes with ; between them: a colour, then "fill", "line" or "text x,y", then the path or the words.
        static Part Chart(string name)
        {
            var shapes = Charts[name].Split(';');
            return new Part
            {
                Width = ChartWidth,
                Height = ChartHeight,
                Draw = (dc, x, y) =>
                {
                    dc.PushTransform(new TranslateTransform(x, y));
                    foreach (var shape in shapes)
                    {
                        string[] bits = shape.Trim().Split(new[] { ' ' }, 3);
                        if (bits[1] == "text")
                        {
                            int at = bits[2].IndexOf(' ');
                            dc.DrawText(new FormattedText(bits[2].Substring(at + 1), CultureInfo.InvariantCulture, FlowDirection.LeftToRight, Plain, 9, Ink, 1.0), Point.Parse(bits[2].Substring(0, at)));
                        }
                        else if (bits[1] == "fill")
                            dc.DrawGeometry(Solid(bits[0]), null, Geometry.Parse(bits[2]));
                        else
                            dc.DrawGeometry(null, Line(bits[0], 1.8), Geometry.Parse(bits[2]));
                    }
                    dc.Pop();
                }
            };
        }

        // ---------- icons ----------

        public static Geometry Icon(string name)
        {
            Geometry g;
            if (!Icons.TryGetValue(name, out g))
            {
                g = Geometry.Parse(IconData(name));
                g.Freeze();
                Icons[name] = g;
            }
            return g;
        }

        public static Geometry Icon(GuideGroup group)
        {
            return Icon(group.ToString());
        }

        // The topic a kind of task belongs to, also when its questions are all shown.
        public static Geometry Icon(GuideTask task)
        {
            var recipe = GuideCatalog.Find(task.Recipe);
            if (recipe == null)
                foreach (var one in GuideCatalog.All)
                    if (one.Kind == task.Kind && one.Full)
                    {
                        recipe = one;
                        break;
                    }
            return Icon(recipe == null ? "own" : recipe.Group.ToString());
        }

        public static FrameworkElement Glyph(Geometry icon, double size)
        {
            var path = new Path
            {
                Data = icon,
                Stroke = Accent,
                StrokeThickness = 1.8,
                StrokeLineJoin = PenLineJoin.Round,
                StrokeStartLineCap = PenLineCap.Round,
                StrokeEndLineCap = PenLineCap.Round,
                Width = 24,
                Height = 24
            };
            return new Viewbox { Width = size, Height = size, Child = path, IsHitTestVisible = false };
        }

        // On a 24 x 24 grid, like PipelineIcons.
        static string IconData(string name)
        {
            switch (name)
            {
                // Two overlapping circles.
                case "Compare": return "M9,5 A7,7 0 1 1 9,19 A7,7 0 1 1 9,5 Z M15,5 A7,7 0 1 1 15,19 A7,7 0 1 1 15,5 Z";
                // A value going from one table into another.
                case "Fill": return "M2,4 H9 V20 H2 Z M15,4 H22 V20 H15 Z M2,9 H9 M15,9 H22 M6,14 H18 M15.5,11.5 L18,14 L15.5,16.5";
                // Rows with a plus below.
                case "AddRows": return "M3,3 H21 V12 H3 Z M3,7.5 H21 M12,15 V22 M8.5,18.5 H15.5";
                // Funnel.
                case "Rows": return "M3,4 H21 L14,12 V19 L10,21 V12 Z";
                // Calendar.
                case "Dates": return "M3,5 H21 V21 H3 Z M3,10 H21 M8,2.5 V6 M16,2.5 V6 M7.5,14 H8 M12,14 H12.5 M16.5,14 H17 M7.5,17.5 H8 M12,17.5 H12.5";
                // Two overlapping squares.
                case "Duplicates": return "M8,8 H20 V20 H8 Z M16,8 V4 H4 V16 H8";
                // Sigma.
                case "Totals": return "M18,4 H6 L13,12 L6,20 H18";
                // Lines getting shorter, and an arrow.
                case "Sort": return "M3,5 H13 M3,10 H11 M3,15 H8 M3,20 H6 M18,4 V20 M14.5,16.5 L18,20 L21.5,16.5";
                case "Columns": return "M3,4 H8 V20 H3 Z M9.5,4 H14.5 V20 H9.5 Z M16,4 H21 V20 H16 Z";
                // Broom.
                case "Clean": return "M20,4 L11,13 M8,10 L14,16 L9,21 H4 V15 Z M6,17 L8,19";
                // Calculator.
                case "Numbers": return "M5,2 H19 V22 H5 Z M8,5 H16 V9 H8 Z M8.5,13 H9 M12,13 H12.5 M15.5,13 H16 M8.5,17.5 H9 M12,17.5 H12.5 M15.5,17.5 H16";
                // Clock.
                case "DateMath": return "M12,3 A9,9 0 1 1 12,21 A9,9 0 1 1 12,3 Z M12,7 V12 L16,14";
                // Letter T.
                case "Text": return "M5,7 V4 H19 V7 M12,4 V20 M9,20 H15";
                // Marker pen.
                case "Colours": return "M15,4 L20,9 L10,19 L5,19 L5,14 Z M4,22 H20";
                // Table with a header row.
                case "Format": return "M3,4 H21 V20 H3 Z M3,9 H21 M3,6.5 H21 M9,9 V20 M15,9 V20 M3,14.5 H21";
                // Bar chart on axes.
                case "Charts": return "M3,3 V21 H21 M7,17 V12 M11,17 V7 M15,17 V10 M19,17 V5";
                case "All": return "M3,3 H10 V10 H3 Z M14,3 H21 V10 H14 Z M3,14 H10 V21 H3 Z M14,14 H21 V21 H14 Z";

                // One, several, a folder of, and two Excel files.
                case "file": return "M5,2 H14 L19,7 V22 H5 Z M14,2 V7 H19 M8.5,10.5 L15.5,18.5 M15.5,10.5 L8.5,18.5";
                case "files": return "M8,6 H16 L20,10 V22 H8 Z M16,6 V10 H20 M4,18 V2 H13 M11.5,13 L16.5,19 M16.5,13 L11.5,19";
                case "folder": return "M3,6 H10 L12,8 H21 V19 H3 Z M9.5,10.5 L14.5,16.5 M14.5,10.5 L9.5,16.5";
                case "two": return "M2,5 H10 V19 H2 Z M14,5 H22 V19 H14 Z M4,15.5 L6,8.5 L8,15.5 M4.8,13 H7.2 M16.5,8.5 V15.5 H18 A1.75,1.75 0 0 0 18,12 H16.5 M18,12 A1.75,1.75 0 0 0 18,8.5 H16.5";
                // Each file its own result, or all into one.
                case "each": return "M3,3 H8 V9 H3 Z M3,15 H8 V21 H3 Z M16,3 H21 V9 H16 Z M16,15 H21 V21 H16 Z M10,6 H14 M12.5,4.5 L14,6 L12.5,7.5 M10,18 H14 M12.5,16.5 L14,18 L12.5,19.5";
                case "together": return "M2,3 H7 V9 H2 Z M2,15 H7 V21 H2 Z M15,5 H22 V19 H15 Z M15,9.5 H22 M15,14.5 H22 M9,6 L12.5,11 M9,18 L12.5,13";
                // Where the column names are.
                case "header": return "M3,4 H21 V20 H3 Z M3,9 H21 M5.5,6.5 H8.5 M11,6.5 H13 M15.5,6.5 H18.5 M3,14.5 H21";
                case "headerlower": return "M3,4 H21 V20 H3 Z M3,9.5 H21 M3,14.5 H21 M5.5,12 H8.5 M11,12 H13 M15.5,12 H18.5";
                case "noheader": return "M3,4 H21 V20 H3 Z M3,9.5 H21 M3,14.5 H21 M9,4 V20 M15,4 V20";

                case "add": return "M12,4 V20 M4,12 H20";
                case "save": return "M4,4 H17 L20,7 V20 H4 Z M8,4 V9 H15 V4 M8,20 V14 H16 V20";
                case "run": return "M7,4 L19,12 L7,20 Z";
                // A page with a plus, a workbook with a new sheet tab, and an arrow back into the page.
                case "newfile": return "M5,2 H14 L19,7 V22 H5 Z M14,2 V7 H19 M12,11 V18 M8.5,14.5 H15.5";
                case "newsheet": return "M3,3 H21 V16 H3 Z M3,16 V21 H9 V16 M9,21 H15 V16 M18.5,18 V22 M16.5,20 H20.5 M3,8 H21 M10,3 V16";
                case "update": return "M3,3 H16 V9 M3,3 V21 H10 M3,8 H16 M21,12 A5.5,5.5 0 1 1 15,12.5 M15,9 V12.8 H19";
                // Sliders.
                default: return "M3,6 H21 M3,12 H21 M3,18 H21 M8,4 V8 M16,10 V14 M10,16 V20";
            }
        }
    }
}

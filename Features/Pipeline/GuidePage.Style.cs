using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Features.Chart;
using OfficeWorkAssistant.Features.FormatSheet;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // The questions about how the result looks: colours, format, chart. See GuideStyles.cs for what they become.
    public partial class GuidePage
    {
        static readonly string[] NumberFormats = { "", "0", "0.00", "#,##0", "#,##0.00", "0%", "0.00%", "dd/MM/yyyy", "dd/MM/yyyy HH:mm", "@" };
        static readonly string[] NumberFormatLabels = { "as it is", "1235", "1234.50", "1,235", "1,234.50", "12%", "12.34%", "25/12/2026", "25/12/2026 14:30", "text" };

        // The looks opened for editing.
        readonly HashSet<string> _openLooks = new HashSet<string>();

        // ---------- colours ----------

        void RenderHighlight(DataTable input)
        {
            Question.Children.Add(Tick("Use conditions or values from another file too", _draft.WithOther, on => { _draft.WithOther = on; ChangedShape(); }));
            DataTable other = null;
            if (_draft.WithOther)
            {
                other = RenderOther();
                if (other == null)
                    return;
                RenderMatch(input, other);
                if (_draft.Match != GuideMatch.Position)
                {
                    Ask("When several rows of the other file match");
                    Question.Children.Add(Cards(new[] { false, true }, x => x ? "Use the last one" : "Use the first one", _draft.UseLast, x => { _draft.UseLast = x; Changed(); }));
                }
            }
            if (_draft.Marks.Count == 0)
                _draft.Marks.Add(new GuideMark());
            for (var i = 0; i < _draft.Marks.Count; i++)
                RenderMark(input, other, _draft.Marks[i], i);
            var add = Row(null);
            add.Children.Add(SmallButton("+ Another rule", () => { _draft.Marks.Add(new GuideMark()); ChangedShape(); }));
            Question.Children.Add(add);
            if (_draft.Marks.Count > 1)
                Question.Children.Add(Text("Where rules overlap, a later one paints over an earlier one, and single cells show over whole rows. Rules about repeated values always go first.", HintBrush));
        }

        void RenderMark(DataTable input, DataTable other, GuideMark mark, int index)
        {
            var marks = _draft.Marks;
            var title = Row(null);
            title.Children.Add(new TextBlock { Text = "Rule " + (index + 1).ToString(CultureInfo.InvariantCulture), FontWeight = FontWeights.SemiBold, Foreground = TitleBrush, Margin = new Thickness(0, 8, 12, 6), VerticalAlignment = VerticalAlignment.Center });
            if (marks.Count > 1)
            {
                var up = SmallButton("Up", () => { marks.RemoveAt(index); marks.Insert(index - 1, mark); _openLooks.Clear(); ChangedShape(); });
                up.IsEnabled = index > 0;
                var down = SmallButton("Down", () => { marks.RemoveAt(index); marks.Insert(index + 1, mark); _openLooks.Clear(); ChangedShape(); });
                down.IsEnabled = index < marks.Count - 1;
                title.Children.Add(up);
                title.Children.Add(down);
                title.Children.Add(SmallButton("Remove", () => { marks.Remove(mark); _openLooks.Clear(); ChangedShape(); }));
            }
            Question.Children.Add(title);

            var kinds = new List<GuideMarkKind>((GuideMarkKind[])Enum.GetValues(typeof(GuideMarkKind)));
            if (other == null)
                kinds.RemoveAll(k => GuideStyles.ReadsOther(k) && k != mark.Kind);
            var when = Row("Colour when");
            when.Children.Add(Pick(kinds, GuideStyles.MarkLabel, mark.Kind, 270, k =>
            {
                // Conditions name columns that the other kind may not offer.
                if (k == GuideMarkKind.Cells || mark.Kind == GuideMarkKind.Cells)
                    mark.Tests.Clear();
                mark.Kind = k;
                mark.Target = k == GuideMarkKind.Differs ? GuideMarkTarget.Differing : mark.Target == GuideMarkTarget.Differing ? GuideMarkTarget.Row : mark.Target;
                ChangedShape();
            }));
            Question.Children.Add(when);

            var source = GuideStyles.Source(input, other);
            switch (mark.Kind)
            {
                case GuideMarkKind.When:
                    RenderTests(source, mark.Tests, mark.MatchAll, all => mark.MatchAll = all);
                    break;
                case GuideMarkKind.Cells:
                    Question.Children.Add(Text("Check the cells of these columns, each for itself:", HintBrush));
                    Question.Children.Add(ColumnTicks(input, mark.Columns, ChangedShape));
                    if (mark.Tests.Count == 0)
                        mark.Tests.Add(new GuideTest { Column = GuideStyles.CellName });
                    if (mark.Columns.Count > 0)
                        RenderTests(GuideStyles.CellSource(input, other, mark.Columns), mark.Tests, mark.MatchAll, all => mark.MatchAll = all);
                    break;
                case GuideMarkKind.EachValue:
                    RenderValueColors(source, mark);
                    break;
                case GuideMarkKind.Duplicates:
                    Question.Children.Add(Text("Colour every row whose values repeat in these columns together:", HintBrush));
                    Question.Children.Add(ColumnTicks(input, mark.Keys, Changed));
                    break;
                case GuideMarkKind.Formula:
                    RenderFormulaBox(source, mark.Formula, t => mark.Formula = t, other == null ? "Colour a row when this is true. Click a column to put it in."
                        : "Colour a row when this is true. $1_ is this file, $2_ the matching row of the other one. Click a column to put it in.");
                    break;
                case GuideMarkKind.Differs:
                    if (other == null)
                        break;
                    Question.Children.Add(Cards(new[] { true, false }, x => x ? "Compare every column both files have" : "Compare chosen columns", mark.AllColumns, x =>
                    {
                        mark.AllColumns = x;
                        if (!x && mark.Pairs.Count == 0)
                            mark.Pairs.Add(new GuidePair());
                        ChangedShape();
                    }));
                    if (!mark.AllColumns)
                        RenderPairs(input, other, mark.Pairs, "Compare", "with", "+ Another pair");
                    var ignore = Row("Ignore number differences up to");
                    ignore.Children.Add(TextField(mark.Tolerance, 70, t => { mark.Tolerance = t; Changed(); }));
                    ignore.Children.Add(Label("(blank = none)"));
                    Question.Children.Add(ignore);
                    break;
            }

            if (mark.Kind != GuideMarkKind.Cells)
            {
                var targets = new List<GuideMarkTarget> { GuideMarkTarget.Row, GuideMarkTarget.Columns };
                if (mark.Kind == GuideMarkKind.Differs)
                    targets.Insert(0, GuideMarkTarget.Differing);
                Question.Children.Add(Label("What gets the colour?"));
                Question.Children.Add(Cards(targets, t => t == GuideMarkTarget.Row ? "The whole row" : t == GuideMarkTarget.Columns ? "Only some cells of the row" : "The cells that differ",
                    mark.Target, t => { mark.Target = t; ChangedShape(); }));
                if (mark.Target == GuideMarkTarget.Columns)
                    Question.Children.Add(ColumnTicks(input, mark.Columns, Changed));
            }
            if (mark.Kind != GuideMarkKind.EachValue)
                RenderLook("mark" + index.ToString(CultureInfo.InvariantCulture), "Look", mark.Style, true);
            if (marks.Count > 1 && index < marks.Count - 1 && mark.Kind != GuideMarkKind.Duplicates && !(mark.Kind == GuideMarkKind.Differs && mark.Target == GuideMarkTarget.Differing))
                Question.Children.Add(Tick("Later rules leave these alone", mark.Stop, on => { mark.Stop = on; Changed(); }));
        }

        void RenderValueColors(DataTable source, GuideMark mark)
        {
            var row = Row("Values of");
            row.Children.Add(ColumnBox(source, mark.Column, name =>
            {
                mark.Column = name;
                GuideStyles.FillColors(mark, source);
                ChangedShape();
            }));
            if (mark.Column.Length > 0)
                row.Children.Add(SmallButton("Read the values again", () => { GuideStyles.FillColors(mark, source); ChangedShape(); }));
            Question.Children.Add(row);
            if (mark.Colors.Count == GuideStyles.MaxColors)
                Question.Children.Add(Text("Only the first " + GuideStyles.MaxColors.ToString(CultureInfo.InvariantCulture) + " values get a colour.", HintBrush));
            foreach (var one in mark.Colors)
            {
                var color = one;
                var line = Row(null);
                line.Children.Add(new TextBlock { Text = color.Value, Width = 150, TextTrimming = TextTrimming.CharacterEllipsis, ToolTip = color.Value, VerticalAlignment = VerticalAlignment.Center });
                line.Children.Add(Swatches(NamedColors.FillNames, color.Fill, c => { color.Fill = c; ChangedShape(); }));
                Question.Children.Add(line);
            }
        }

        // ---------- a look ----------

        // A sample with its description; opened, everything a cell can have.
        void RenderLook(string key, string label, CellStyle style, bool colorsFirst)
        {
            var row = Row(label);
            row.Children.Add(new Border
            {
                Child = new TextBlock
                {
                    Text = "Sample 1,234",
                    Foreground = BrushOf(style.FontColor) ?? Brushes.Black,
                    FontWeight = style.Bold ? FontWeights.Bold : FontWeights.Normal,
                    FontStyle = style.Italic ? FontStyles.Italic : FontStyles.Normal,
                    TextDecorations = style.Underline ? TextDecorations.Underline : style.Strike ? TextDecorations.Strikethrough : null
                },
                Background = BrushOf(style.Fill) ?? Brushes.White,
                BorderBrush = style.Border == CellBorder.None ? CardBorder : Brushes.Black,
                BorderThickness = new Thickness(style.Border == CellBorder.Thick ? 2 : 1),
                Padding = new Thickness(8, 3, 8, 3),
                Margin = new Thickness(0, 0, 8, 6)
            });
            if (colorsFirst)
                row.Children.Add(Swatches(NamedColors.FillNames, style.Fill, c => { style.Fill = c; ChangedShape(); }));
            bool open = _openLooks.Contains(key);
            row.Children.Add(SmallButton(open ? "Less" : colorsFirst ? "More..." : "Change...", () =>
            {
                if (!_openLooks.Remove(key))
                    _openLooks.Add(key);
                ReshowTask();
            }));
            if (!style.IsEmpty)
                row.Children.Add(new TextBlock { Text = style.Describe(), Foreground = HintBrush, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 0, 6) });
            Question.Children.Add(row);
            if (!open)
                return;

            var panel = new StackPanel();
            if (!colorsFirst)
                panel.Children.Add(Labelled("Fill", Swatches(NamedColors.FillNames, style.Fill, c => { style.Fill = c; ChangedShape(); })));
            panel.Children.Add(Labelled("Text colour", Swatches(NamedColors.TextNames, style.FontColor, c => { style.FontColor = c; ChangedShape(); })));
            var own = Row("Other colours");
            own.Children.Add(Label("fill"));
            own.Children.Add(TextField(NamedColors.NameOf(style.Fill), 90, t => { style.Fill = NamedColors.ToHex(t) ?? t; Changed(); }));
            own.Children.Add(Label("text"));
            own.Children.Add(TextField(NamedColors.NameOf(style.FontColor), 90, t => { style.FontColor = NamedColors.ToHex(t) ?? t; Changed(); }));
            own.Children.Add(Label("a name or #RRGGBB; blank = none"));
            panel.Children.Add(own);
            var font = Row(null);
            font.Children.Add(Flag("Bold", style.Bold, on => { style.Bold = on; ChangedShape(); }));
            font.Children.Add(Flag("Italic", style.Italic, on => { style.Italic = on; ChangedShape(); }));
            font.Children.Add(Flag("Underline", style.Underline, on => { style.Underline = on; ChangedShape(); }));
            font.Children.Add(Flag("Strikethrough", style.Strike, on => { style.Strike = on; ChangedShape(); }));
            font.Children.Add(Flag("Wrap text", style.Wrap, on => { style.Wrap = on; ChangedShape(); }));
            panel.Children.Add(font);
            var place = Row("Border");
            place.Children.Add(Pick(new[] { CellBorder.None, CellBorder.Thin, CellBorder.Thick }, b => b == CellBorder.None ? "as it is" : b.ToString(), style.Border, 80, b => { style.Border = b; ChangedShape(); }));
            place.Children.Add(Label("Align"));
            place.Children.Add(Pick((CellAlign[])Enum.GetValues(typeof(CellAlign)), a => a == CellAlign.General ? "as it is" : a.ToString(), style.Align, 80, a => { style.Align = a; ChangedShape(); }));
            place.Children.Add(Pick((CellVerticalAlign[])Enum.GetValues(typeof(CellVerticalAlign)), a => a == CellVerticalAlign.Default ? "as it is" : a.ToString(), style.VerticalAlign, 80, a => { style.VerticalAlign = a; ChangedShape(); }));
            panel.Children.Add(place);
            panel.Children.Add(FormatRow(style));
            Question.Children.Add(new Border { Child = panel, BorderBrush = CardBorder, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(4), Padding = new Thickness(8, 8, 8, 2), Margin = new Thickness(0, 0, 0, 8) });
        }

        // Number formats by what they look like, or any Excel format.
        FrameworkElement FormatRow(CellStyle style)
        {
            var row = Row("Show numbers and dates as");
            const string own = "\u0001";
            string format = style.NumberFormat ?? "";
            var choices = new List<string>(NumberFormats) { own };
            bool known = Array.IndexOf(NumberFormats, format) >= 0;
            row.Children.Add(Pick(choices, f => f == own ? "my own format" : NumberFormatLabels[Array.IndexOf(NumberFormats, f)], known ? format : own, 140,
                f => { style.NumberFormat = f == own ? "#,##0.000" : f; ChangedShape(); }));
            if (!known)
                row.Children.Add(TextField(format, 140, t => { style.NumberFormat = t; Changed(); }));
            return row;
        }

        static FrameworkElement Labelled(string label, FrameworkElement control)
        {
            var row = Row(label);
            row.Children.Add(control);
            return row;
        }

        static CheckBox Flag(string text, bool on, Action<bool> set)
        {
            var box = Tick(text, on, set);
            box.Margin = new Thickness(0, 0, 14, 6);
            return box;
        }

        // Colours to click; the first, crossed one is none.
        static WrapPanel Swatches(string[] names, string current, Action<string> set)
        {
            var panel = new WrapPanel { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 6) };
            var all = new List<string> { "" };
            all.AddRange(names);
            string chosen = NamedColors.ToHex(current) ?? "";
            foreach (var one in all)
            {
                string hex = NamedColors.ToHex(one);
                var button = new Button
                {
                    Width = 24,
                    Height = 22,
                    Margin = new Thickness(0, 0, 3, 3),
                    Padding = new Thickness(0),
                    ToolTip = one.Length == 0 ? "None" : one,
                    Background = Brushes.Transparent,
                    BorderBrush = chosen == hex ? OpenBorder : CardBorder,
                    BorderThickness = new Thickness(chosen == hex ? 3 : 1),
                    // Inside the button, so pointing at it does not hide the colour.
                    Content = one.Length == 0 ? (object)"x" : new Border { Background = BrushOf(hex), Width = 16, Height = 14 }
                };
                System.Windows.Automation.AutomationProperties.SetName(button, one.Length == 0 ? "No colour" : one);
                button.Click += (s, e) => set(hex);
                panel.Children.Add(button);
            }
            return panel;
        }

        static Brush BrushOf(string color)
        {
            byte r;
            byte g;
            byte b;
            return NamedColors.TryRgb(color, out r, out g, out b) ? Frozen(r, g, b) : null;
        }

        // ---------- format ----------

        void RenderFormat(DataTable input)
        {
            var format = _draft.Format;
            Question.Children.Add(Text("Widths, filters, the header and number formats show in the saved Excel file; the preview only shows colours and bold.", HintBrush));
            Ask("The header row");
            Question.Children.Add(Tick("Give it its own look", format.StyleHeader, on => { format.StyleHeader = on; ChangedShape(); }));
            if (format.StyleHeader)
                RenderLook("header", "Look", format.Header, false);
            Question.Children.Add(Tick("Keep it in view when scrolling", format.FreezeHeader, on => { format.FreezeHeader = on; Changed(); }));
            Question.Children.Add(Tick("Show filter buttons", format.AutoFilter, on => { format.AutoFilter = on; Changed(); }));

            Ask("The rows");
            Question.Children.Add(Tick("Shade every second row", format.BandRows, on => { format.BandRows = on; ChangedShape(); }));
            if (format.BandRows)
                Question.Children.Add(Labelled("Colour", Swatches(NamedColors.FillNames, format.BandFill, c => { format.BandFill = c.Length == 0 ? "#F2F2F2" : c; ChangedShape(); })));
            if (format.DataRows == null)
                format.DataRows = new CellStyle();
            RenderLook("rows", "Look of all rows", format.DataRows, false);

            Ask("The whole sheet");
            Question.Children.Add(Tick("Fit the columns to their contents", format.AutoFit, on => { format.AutoFit = on; Changed(); }));
            Question.Children.Add(Tick("Right-to-left", format.RightToLeft, on => { format.RightToLeft = on; Changed(); }));
            var freeze = Row("Keep the first");
            freeze.Children.Add(NumberBox(format.FreezeColumns, 0, 100, n => { format.FreezeColumns = n; Changed(); }));
            freeze.Children.Add(Label("columns in view when scrolling"));
            Question.Children.Add(freeze);
            var width = Row("Width of every column");
            width.Children.Add(WidthBox(format.DefaultColumnWidth, w => format.DefaultColumnWidth = w));
            Question.Children.Add(width);
            if (format.SheetCells == null)
                format.SheetCells = new CellStyle();
            RenderLook("sheet", "Look of header and rows", format.SheetCells, false);
            if (format.SheetCells.Border != CellBorder.None)
                Question.Children.Add(Tick("Borders only around cells with a value", format.BorderValuesOnly, on => { format.BorderValuesOnly = on; Changed(); }));

            Ask("Single columns");
            for (var i = 0; i < format.Columns.Count; i++)
            {
                var column = format.Columns[i];
                if (column.Style == null)
                    column.Style = new CellStyle();
                var row = Row(null);
                row.Children.Add(ColumnBox(input, column.Column, name => { column.Column = name; Changed(); }));
                row.Children.Add(Label("width"));
                row.Children.Add(WidthBox(column.Width, w => column.Width = w));
                row.Children.Add(SmallButton("Remove", () => { format.Columns.Remove(column); _openLooks.Clear(); ChangedShape(); }));
                Question.Children.Add(row);
                Question.Children.Add(FormatRow(column.Style));
                RenderLook("column" + i.ToString(CultureInfo.InvariantCulture), "Look", column.Style, false);
            }
            var add = Row(null);
            add.Children.Add(SmallButton("+ Format a column", () => { format.Columns.Add(new ColumnFormat { Style = new CellStyle() }); ChangedShape(); }));
            Question.Children.Add(add);
        }

        // Blank = automatic. A wrong width stays red and changes nothing.
        FrameworkElement WidthBox(double width, Action<double> set)
        {
            var box = new TextBox { Text = width > 0 ? width.ToString("0.##", CultureInfo.InvariantCulture) : "", Width = 50, Margin = new Thickness(0, 0, 8, 6), Padding = new Thickness(2), ToolTip = "In characters, up to 255. Blank = automatic." };
            box.TextChanged += (s, e) =>
            {
                double number;
                if (ColumnFormat.TryWidth(box.Text, out number))
                {
                    box.ClearValue(Control.BorderBrushProperty);
                    set(number);
                    Changed();
                }
                else
                    box.BorderBrush = ErrorBrush;
            };
            return box;
        }

        // ---------- chart ----------

        void RenderChart(DataTable input)
        {
            var chart = _draft.Chart;
            Question.Children.Add(Text("The chart is drawn in the saved Excel file; it does not show in the preview.", HintBrush));
            Question.Children.Add(Cards((ChartType[])Enum.GetValues(typeof(ChartType)), ChartWork.TypeLabel, chart.Type, t => { chart.Type = t; ChangedShape(); }));
            var category = Row(chart.Type == ChartType.Pie ? "One slice per" : "Along the axis");
            category.Children.Add(ColumnBox(input, chart.Category, name => { chart.Category = name; ChangedShape(); }));
            if (chart.Category.Length > 0)
                category.Children.Add(SmallButton("None", () => { chart.Category = ""; ChangedShape(); }));
            else
                category.Children.Add(Label("(blank = 1, 2, 3...)"));
            Question.Children.Add(category);
            Ask(chart.Type == ChartType.Pie ? "Which numbers? A pie uses the first one." : "Which numbers?");
            // Only columns with numbers can be drawn.
            var numbers = new List<int>();
            for (var i = 0; i < input.Columns.Count; i++)
                if (GuideWork.ColumnType(input, i) == GuideColumnType.Number || chart.Values.Exists(v => GuideWork.IndexOf(input, v) == i))
                    numbers.Add(i);
            if (numbers.Count == 0)
                Question.Children.Add(Text("This data has no column with numbers.", ErrorBrush));
            Question.Children.Add(TickList(numbers, i => ColumnLabel(input, i), i => chart.Values.Exists(v => GuideWork.IndexOf(input, v) == i), (i, on) =>
            {
                chart.Values.RemoveAll(v => GuideWork.IndexOf(input, v) == i || GuideWork.IndexOf(input, v) < 0);
                if (on)
                    chart.Values.Add(ExcelColumns.StableName(input, i));
                Changed();
            }));
            var title = Row("Title");
            title.Children.Add(TextField(chart.Title, 260, t => { chart.Title = t; Changed(); }));
            Question.Children.Add(title);
            Ask("Where?");
            Question.Children.Add(Cards(new[] { ChartPlacement.BesideData, ChartPlacement.OwnSheet }, p => p == ChartPlacement.BesideData ? "Next to the data" : "On its own sheet",
                chart.Placement, p => { chart.Placement = p; ChangedShape(); }));
            if (chart.Placement == ChartPlacement.OwnSheet)
            {
                var sheet = Row("Name of that sheet");
                sheet.Children.Add(TextField(chart.SheetName, 180, t => { chart.SheetName = t; Changed(); }));
                sheet.Children.Add(Label("(blank = automatic)"));
                Question.Children.Add(sheet);
            }
            Question.Children.Add(Cards((ChartSize[])Enum.GetValues(typeof(ChartSize)), z => z.ToString(), chart.Size, z => { chart.Size = z; Changed(); }));
            Question.Children.Add(Tick("Show the legend", chart.Legend, on => { chart.Legend = on; Changed(); }));
            Question.Children.Add(Tick("Show the values on the chart", chart.DataLabels, on => { chart.DataLabels = on; Changed(); }));
            Question.Children.Add(Tick("Leave out the last row, such as a total", chart.SkipLastRow, on => { chart.SkipLastRow = on; Changed(); }));
            if (chart.Type == ChartType.Pie)
                return;
            Question.Children.Add(Tick("Stack the numbers on top of each other", chart.Stacked, on => { chart.Stacked = on; Changed(); }));
            var axes = Row("Axis titles: along");
            axes.Children.Add(TextField(chart.CategoryTitle, 130, t => { chart.CategoryTitle = t; Changed(); }));
            axes.Children.Add(Label("numbers"));
            axes.Children.Add(TextField(chart.ValueTitle, 130, t => { chart.ValueTitle = t; Changed(); }));
            Question.Children.Add(axes);
        }
    }
}

using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Excel
{
    // The visual match builder shared by Fill columns and Highlight: every connected sheet is a box of columns,
    // and a link between two columns is one test of the match formula. Links in one group must all match;
    // separate groups are alternatives (OR). The window returns the formula; the step stores only that.
    public sealed class MatchBuilderWindow : Window
    {
        static readonly Brush[] GroupBrushes =
        {
            Brushes.SteelBlue, Brushes.DarkOrange, Brushes.SeaGreen, Brushes.MediumOrchid, Brushes.Firebrick, Brushes.Teal
        };
        const int PreviewRows = 1000;

        readonly IList<DataTable> _inputs;
        readonly IList<string> _labels;
        readonly int _output;
        readonly List<MatchLink> _links = new List<MatchLink>();
        readonly Grid _surface = new Grid { Margin = new Thickness(16, 16, 120, 16) };
        // The sheet being changed on the left, the lookup sheets stacked on the right.
        readonly Grid _boxes = new Grid();
        readonly StackPanel _lookups = new StackPanel();
        // Lines go behind the boxes (a link that skips a sheet passes under it); labels and the drag line on top.
        readonly Canvas _wires = new Canvas();
        readonly Canvas _tags = new Canvas();
        readonly Dictionary<string, FrameworkElement> _dots = new Dictionary<string, FrameworkElement>();
        readonly Dictionary<string, Border> _rows = new Dictionary<string, Border>();
        readonly StackPanel _linkList = new StackPanel();
        readonly ComboBox _newGroup = new ComboBox { Width = 110, Margin = new Thickness(6, 0, 6, 0) };
        readonly TextBox _formula = new TextBox { IsReadOnly = true, TextWrapping = TextWrapping.Wrap, FontFamily = new FontFamily("Consolas"), Margin = new Thickness(0, 2, 0, 6) };
        readonly TextBlock _summary = new TextBlock { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 2) };
        readonly TextBlock _examples = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Brushes.DimGray, FontSize = 11 };
        readonly TextBlock _notice = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Brushes.Firebrick, Margin = new Thickness(0, 0, 0, 6), Visibility = Visibility.Collapsed };
        readonly TextBlock _hint = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Brushes.DimGray, Margin = new Thickness(0, 0, 0, 6) };
        int _groupCount = 1;
        MatchLink _selected;
        ColumnRef _pending;
        ColumnRef _dragFrom;
        Path _dragLine;
        bool _handWritten;
        string _result;

        sealed class ColumnRef
        {
            public int Input;
            public string Column;
            public string Key { get { return Input + "|" + Column.ToUpperInvariant(); } }
        }

        MatchBuilderWindow(Window owner, IList<DataTable> inputs, IList<string> labels, int output, string formula)
        {
            _inputs = inputs;
            _labels = labels;
            _output = output;
            Title = "Match builder";
            Owner = owner;
            WindowStartupLocation = owner != null ? WindowStartupLocation.CenterOwner : WindowStartupLocation.CenterScreen;
            Width = 1000;
            Height = 820;
            MinWidth = 520;
            MinHeight = 420;

            var parsed = MatchLinks.FromFormula(formula);
            if (parsed == null)
            {
                _handWritten = true;
                _notice.Text = "The current match formula was typed by hand and cannot be shown as links. It stays as it is " +
                    "unless you add a link here; then the links replace it.";
                _notice.Visibility = Visibility.Visible;
            }
            else
            {
                _links.AddRange(parsed);
                foreach (var l in _links)
                    _groupCount = Math.Max(_groupCount, l.Group + 1);
            }

            _hint.Text = "Drag from a column to a column of another sheet to link them (or click one, then the other). " +
                "Each link is one test. Links in the same group must all match; separate groups are alternatives (OR). " +
                "With no links, rows pair by position.";

            var addGroup = new Button { Content = "Add OR group", Padding = new Thickness(8, 2, 8, 2) };
            addGroup.Click += (s, e) =>
            {
                _groupCount++;
                RefreshGroups();
                _newGroup.SelectedIndex = _groupCount - 1;
            };
            var toolbar = new WrapPanel { Margin = new Thickness(0, 0, 0, 6) };
            toolbar.Children.Add(new TextBlock { Text = "New links go to", VerticalAlignment = VerticalAlignment.Center });
            toolbar.Children.Add(_newGroup);
            toolbar.Children.Add(addGroup);

            var top = new StackPanel { Margin = new Thickness(12, 12, 12, 0) };
            top.Children.Add(_hint);
            top.Children.Add(_notice);
            top.Children.Add(toolbar);

            _surface.Children.Add(_wires);
            _surface.Children.Add(_boxes);
            _surface.Children.Add(_tags);
            _surface.MouseMove += Surface_MouseMove;
            _surface.MouseLeftButtonUp += Surface_MouseUp;
            _surface.SizeChanged += (s, e) => Redraw();
            var canvasScroll = new ScrollViewer
            {
                Content = _surface,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Background = new SolidColorBrush(Color.FromRgb(0xF7, 0xF8, 0xFA))
            };
            canvasScroll.ScrollChanged += (s, e) => Redraw();

            var ok = new Button { Content = "OK", Width = 80, Margin = new Thickness(0, 0, 8, 0), IsDefault = true };
            ok.Click += (s, e) =>
            {
                _result = _handWritten ? formula : MatchLinks.ToFormula(_links);
                DialogResult = true;
            };
            var cancel = new Button { Content = "Cancel", Width = 80, IsCancel = true };
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
            buttons.Children.Add(ok);
            buttons.Children.Add(cancel);

            var bottom = new StackPanel { Margin = new Thickness(12, 6, 12, 12) };
            bottom.Children.Add(new TextBlock { Text = "Links", FontWeight = FontWeights.SemiBold });
            bottom.Children.Add(new ScrollViewer { Content = _linkList, MaxHeight = 170, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
            bottom.Children.Add(new TextBlock { Text = "Match formula", FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 8, 0, 0) });
            bottom.Children.Add(_formula);
            bottom.Children.Add(_summary);
            bottom.Children.Add(_examples);
            bottom.Children.Add(buttons);

            var root = new DockPanel();
            DockPanel.SetDock(top, Dock.Top);
            DockPanel.SetDock(bottom, Dock.Bottom);
            root.Children.Add(top);
            root.Children.Add(bottom);
            root.Children.Add(canvasScroll);
            Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("/OfficeWorkAssistant;component/Excel/EditorStyles.xaml", UriKind.Relative) });
            Content = root;

            BuildBoxes();
            RefreshGroups();
            _newGroup.SelectedIndex = 0;
            Refresh();
            Loaded += (s, e) => Redraw();
        }

        // Returns the new match formula, or null when the window was cancelled. Blank means pair rows by position.
        public static string Edit(Window owner, IList<DataTable> inputs, IList<string> labels, int output, string formula)
        {
            var win = new MatchBuilderWindow(owner, inputs, labels, output, formula ?? "");
            return win.ShowDialog() == true ? win._result : null;
        }

        // ---- Sheet boxes ----

        // The sheet being filled or styled first, then the others in input order.
        List<int> Order()
        {
            var order = new List<int>();
            if (_output >= 1 && _output <= _inputs.Count)
                order.Add(_output);
            for (var i = 1; i <= _inputs.Count; i++)
                if (i != _output)
                    order.Add(i);
            return order;
        }

        void BuildBoxes()
        {
            _boxes.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            _boxes.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(200) });
            _boxes.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            Grid.SetColumn(_lookups, 2);
            _boxes.Children.Add(_lookups);
            var order = Order();
            for (var k = 0; k < order.Count; k++)
            {
                int input = order[k];
                var table = _inputs[input - 1];
                var list = new StackPanel();
                var title = "Input " + input + " - " + (input - 1 < _labels.Count ? _labels[input - 1] : "");
                list.Children.Add(new TextBlock { Text = title, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(10, 8, 10, 0) });
                list.Children.Add(new TextBlock
                {
                    Text = input == _output ? "The sheet this step changes" : "Lookup sheet",
                    FontSize = 11,
                    Foreground = Brushes.Gray,
                    Margin = new Thickness(10, 0, 10, 6)
                });
                for (var c = 0; c < table.Columns.Count; c++)
                    list.Children.Add(ColumnRow(input, table, c));
                var box = new Border
                {
                    Width = 240,
                    Margin = new Thickness(0, k <= 1 ? 0 : 24, 0, 0),
                    VerticalAlignment = VerticalAlignment.Top,
                    Background = Brushes.White,
                    BorderBrush = input == _output ? Brushes.SteelBlue : new SolidColorBrush(Color.FromRgb(0xC8, 0xCD, 0xD4)),
                    BorderThickness = new Thickness(input == _output ? 2 : 1),
                    CornerRadius = new CornerRadius(6),
                    Child = list,
                    Padding = new Thickness(0, 0, 0, 6)
                };
                if (input == _output)
                    _boxes.Children.Add(box);
                else
                    _lookups.Children.Add(box);
            }
        }

        FrameworkElement ColumnRow(int input, DataTable table, int index)
        {
            var reference = new ColumnRef { Input = input, Column = ExcelColumns.FormulaName(table, index) };
            var left = Dot();
            var right = Dot();
            var text = new StackPanel { Margin = new Thickness(6, 2, 6, 2) };
            text.Children.Add(new TextBlock { Text = ExcelColumns.Label(table, index), TextTrimming = TextTrimming.CharacterEllipsis });
            var sample = Sample(table, index);
            if (sample.Length > 0)
                text.Children.Add(new TextBlock { Text = "e.g. " + sample, FontSize = 10, Foreground = Brushes.Gray, TextTrimming = TextTrimming.CharacterEllipsis });
            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            Grid.SetColumn(text, 1);
            Grid.SetColumn(right, 2);
            grid.Children.Add(left);
            grid.Children.Add(text);
            grid.Children.Add(right);
            var row = new Border { Child = grid, Background = Brushes.Transparent, Cursor = Cursors.Hand, Tag = reference,
                ToolTip = "Drag to a column of another sheet to link them" };
            row.MouseEnter += (s, e) => { if (!IsMarked(reference)) row.Background = new SolidColorBrush(Color.FromRgb(0xEE, 0xF3, 0xFA)); };
            row.MouseLeave += (s, e) => { if (!IsMarked(reference)) row.Background = Brushes.Transparent; };
            row.MouseLeftButtonDown += (s, e) =>
            {
                _dragFrom = reference;
                _surface.CaptureMouse();
                e.Handled = true;
            };
            _dots[reference.Key + "|L"] = left;
            _dots[reference.Key + "|R"] = right;
            _rows[reference.Key] = row;
            return row;
        }

        static FrameworkElement Dot()
        {
            return new Ellipse
            {
                Width = 10,
                Height = 10,
                Margin = new Thickness(-5, 0, -5, 0),
                Fill = Brushes.White,
                Stroke = Brushes.SlateGray,
                StrokeThickness = 1.5,
                VerticalAlignment = VerticalAlignment.Center
            };
        }

        static string Sample(DataTable table, int column)
        {
            for (var r = 0; r < table.Rows.Count && r < 50; r++)
            {
                var text = ExpressionEngine.ToText(table.Rows[r][column]).Trim();
                if (text.Length > 0)
                    return text.Length > 30 ? text.Substring(0, 30) + "..." : text;
            }
            return "";
        }

        bool IsMarked(ColumnRef reference)
        {
            return _pending != null && _pending.Key == reference.Key;
        }

        // ---- Linking by drag or by two clicks ----

        void Surface_MouseMove(object sender, MouseEventArgs e)
        {
            if (_dragFrom == null)
                return;
            var from = DotPoint(_dragFrom, e.GetPosition(_surface).X);
            if (from == null)
                return;
            if (_dragLine == null)
            {
                _dragLine = new Path { Stroke = Brushes.Gray, StrokeThickness = 2, StrokeDashArray = new DoubleCollection { 4, 3 }, IsHitTestVisible = false };
                _tags.Children.Add(_dragLine);
            }
            _dragLine.Data = Curve(from.Value, e.GetPosition(_surface));
        }

        void Surface_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if (_dragFrom == null)
                return;
            var from = _dragFrom;
            _dragFrom = null;
            _surface.ReleaseMouseCapture();
            if (_dragLine != null)
            {
                _tags.Children.Remove(_dragLine);
                _dragLine = null;
            }
            var target = RowAt(e.GetPosition(_surface));
            if (target != null && target.Input != from.Input)
            {
                AddLink(from, target);
                return;
            }
            if (target != null && target.Key == from.Key)
            {
                // A click: the first one marks the column, the second (on another sheet) links them.
                if (_pending != null && _pending.Input != from.Input)
                {
                    var first = _pending;
                    SetPending(null);
                    AddLink(first, from);
                }
                else
                    SetPending(IsMarked(from) ? null : from);
            }
        }

        ColumnRef RowAt(Point at)
        {
            foreach (var pair in _rows)
            {
                var row = pair.Value;
                var topLeft = row.TranslatePoint(new Point(0, 0), _surface);
                if (at.X >= topLeft.X && at.X <= topLeft.X + row.ActualWidth && at.Y >= topLeft.Y && at.Y <= topLeft.Y + row.ActualHeight)
                    return (ColumnRef)row.Tag;
            }
            return null;
        }

        void SetPending(ColumnRef reference)
        {
            if (_pending != null && _rows.ContainsKey(_pending.Key))
                _rows[_pending.Key].Background = Brushes.Transparent;
            _pending = reference;
            if (_pending != null)
                _rows[_pending.Key].Background = new SolidColorBrush(Color.FromRgb(0xFF, 0xF1, 0xC6));
        }

        void AddLink(ColumnRef a, ColumnRef b)
        {
            SetPending(null);
            // The sheet being changed (or the lower input) on the left, so the formula reads $1_ID == $2_Code.
            if (b.Input == _output || (a.Input != _output && b.Input < a.Input))
            {
                var t = a;
                a = b;
                b = t;
            }
            int group = Math.Max(0, _newGroup.SelectedIndex);
            foreach (var l in _links)
            {
                if (l.Group == group && l.LeftInput == a.Input && l.RightInput == b.Input &&
                    string.Equals(l.LeftColumn, a.Column, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(l.RightColumn, b.Column, StringComparison.OrdinalIgnoreCase))
                {
                    _selected = l;
                    Refresh();
                    return;
                }
            }
            var link = new MatchLink { LeftInput = a.Input, LeftColumn = a.Column, RightInput = b.Input, RightColumn = b.Column, Group = group };
            if (_handWritten)
            {
                // The first link replaces the hand-typed formula.
                _handWritten = false;
                _notice.Visibility = Visibility.Collapsed;
            }
            _links.Add(link);
            _selected = link;
            Refresh();
        }

        // ---- Drawing ----

        void Redraw()
        {
            Dispatcher.BeginInvoke(new Action(DrawWires), DispatcherPriority.Loaded);
        }

        void DrawWires()
        {
            _wires.Children.Clear();
            _tags.Children.Clear();
            if (_dragLine != null)
                _tags.Children.Add(_dragLine);
            foreach (var link in _links)
            {
                var a = new ColumnRef { Input = link.LeftInput, Column = link.LeftColumn };
                var b = new ColumnRef { Input = link.RightInput, Column = link.RightColumn };
                if (!_rows.ContainsKey(a.Key) || !_rows.ContainsKey(b.Key))
                    continue;
                var ra = _rows[a.Key].TranslatePoint(new Point(0, 0), _surface);
                var rb = _rows[b.Key].TranslatePoint(new Point(0, 0), _surface);
                bool loop = link.LeftInput != _output && link.RightInput != _output;
                var pa = loop ? DotPoint(a, double.MaxValue) : DotPoint(a, rb.X);
                var pb = loop ? DotPoint(b, double.MaxValue) : DotPoint(b, ra.X);
                if (pa == null || pb == null)
                    continue;
                var brush = GroupBrushes[link.Group % GroupBrushes.Length];
                bool selected = link == _selected;
                var line = new Path
                {
                    Data = loop ? Loop(pa.Value, pb.Value) : Curve(pa.Value, pb.Value),
                    Stroke = brush,
                    StrokeThickness = selected ? 3.5 : 2,
                    Cursor = Cursors.Hand,
                    ToolTip = Describe(link)
                };
                var current = link;
                line.MouseLeftButtonDown += (s, e) => { _selected = current; Refresh(); e.Handled = true; };
                _wires.Children.Add(line);

                var tag = new Border
                {
                    Background = selected ? brush : Brushes.White,
                    BorderBrush = brush,
                    BorderThickness = new Thickness(1.5),
                    CornerRadius = new CornerRadius(8),
                    Padding = new Thickness(6, 0, 6, 1),
                    Cursor = Cursors.Hand,
                    ToolTip = Describe(link),
                    Child = new TextBlock
                    {
                        Text = (link.Trim ? "trim " : "") + MatchLinks.OpLabel(link.Op) + (_groupCount > 1 ? "  G" + (link.Group + 1) : ""),
                        FontSize = 11,
                        Foreground = selected ? Brushes.White : brush
                    }
                };
                tag.MouseLeftButtonDown += (s, e) => { _selected = current; Refresh(); e.Handled = true; };
                tag.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                Canvas.SetLeft(tag, (loop ? Math.Max(pa.Value.X, pb.Value.X) + 60 : (pa.Value.X + pb.Value.X) / 2) - tag.DesiredSize.Width / 2);
                Canvas.SetTop(tag, (pa.Value.Y + pb.Value.Y) / 2 - tag.DesiredSize.Height / 2);
                _tags.Children.Add(tag);
            }
            foreach (var pair in _dots)
            {
                var ellipse = (Ellipse)pair.Value;
                ellipse.Fill = Brushes.White;
            }
            foreach (var link in _links)
            {
                Mark(link.LeftInput, link.LeftColumn, link.Group);
                Mark(link.RightInput, link.RightColumn, link.Group);
            }
        }

        void Mark(int input, string column, int group)
        {
            var key = new ColumnRef { Input = input, Column = column }.Key;
            FrameworkElement dot;
            if (_dots.TryGetValue(key + "|L", out dot))
                ((Ellipse)dot).Fill = GroupBrushes[group % GroupBrushes.Length];
            if (_dots.TryGetValue(key + "|R", out dot))
                ((Ellipse)dot).Fill = GroupBrushes[group % GroupBrushes.Length];
        }

        // The dot on the side of the column that faces otherX.
        Point? DotPoint(ColumnRef reference, double otherX)
        {
            Border row;
            if (!_rows.TryGetValue(reference.Key, out row) || row.ActualWidth == 0)
                return null;
            var topLeft = row.TranslatePoint(new Point(0, 0), _surface);
            bool right = otherX > topLeft.X + row.ActualWidth / 2;
            return new Point(right ? topLeft.X + row.ActualWidth : topLeft.X, topLeft.Y + row.ActualHeight / 2);
        }

        // Two right-side dots joined by a curve that bulges out to the right.
        static Geometry Loop(Point a, Point b)
        {
            double x = Math.Max(a.X, b.X) + 80;
            var figure = new PathFigure { StartPoint = a };
            figure.Segments.Add(new BezierSegment(new Point(x, a.Y), new Point(x, b.Y), b, true));
            var geometry = new PathGeometry();
            geometry.Figures.Add(figure);
            return geometry;
        }

        static Geometry Curve(Point a, Point b)
        {
            double bend = Math.Max(40, Math.Abs(b.X - a.X) / 2);
            var c1 = new Point(a.X + (b.X >= a.X ? bend : -bend), a.Y);
            var c2 = new Point(b.X + (b.X >= a.X ? -bend : bend), b.Y);
            var figure = new PathFigure { StartPoint = a };
            figure.Segments.Add(new BezierSegment(c1, c2, b, true));
            var geometry = new PathGeometry();
            geometry.Figures.Add(figure);
            return geometry;
        }

        // ---- Links list, formula and preview ----

        void RefreshGroups()
        {
            int keep = _newGroup.SelectedIndex;
            _newGroup.Items.Clear();
            for (var g = 0; g < _groupCount; g++)
                _newGroup.Items.Add("Group " + (g + 1));
            _newGroup.SelectedIndex = Math.Max(0, Math.Min(keep, _groupCount - 1));
        }

        void Refresh()
        {
            BuildLinkList();
            var formula = _handWritten ? null : MatchLinks.ToFormula(_links);
            _formula.Text = _handWritten ? "(the typed formula is kept)" : formula.Length == 0 ? "(blank: rows pair by position)" : formula;
            Preview(formula);
            Redraw();
        }

        void BuildLinkList()
        {
            _linkList.Children.Clear();
            if (_links.Count == 0)
            {
                _linkList.Children.Add(new TextBlock { Text = "No links yet.", Foreground = Brushes.Gray });
                return;
            }
            var sorted = new List<MatchLink>(_links);
            sorted.Sort((x, y) => x.Group.CompareTo(y.Group));
            int lastGroup = -1;
            foreach (var link in sorted)
            {
                if (_groupCount > 1 && link.Group != lastGroup)
                {
                    _linkList.Children.Add(new TextBlock
                    {
                        Text = (lastGroup >= 0 ? "OR  " : "") + "Group " + (link.Group + 1) + ": all of these",
                        FontWeight = FontWeights.SemiBold,
                        Foreground = GroupBrushes[link.Group % GroupBrushes.Length],
                        Margin = new Thickness(0, 4, 0, 2)
                    });
                    lastGroup = link.Group;
                }
                _linkList.Children.Add(LinkRow(link));
            }
        }

        FrameworkElement LinkRow(MatchLink link)
        {
            var current = link;
            var op = new ComboBox { Width = 100, Margin = new Thickness(6, 0, 6, 0) };
            foreach (var o in MatchLinks.Ops)
                op.Items.Add(MatchLinks.OpLabel(o));
            op.SelectedIndex = Math.Max(0, Array.IndexOf(MatchLinks.Ops, link.Op));
            op.SelectionChanged += (s, e) => { current.Op = MatchLinks.Ops[Math.Max(0, op.SelectedIndex)]; _selected = current; Refresh(); };
            var trim = new CheckBox { Content = "ignore extra spaces", IsChecked = link.Trim, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(6, 0, 6, 0) };
            trim.Click += (s, e) => { current.Trim = trim.IsChecked == true; _selected = current; Refresh(); };
            var group = new ComboBox { Width = 90, Margin = new Thickness(0, 0, 6, 0), ToolTip = "Links in the same group must all match; groups are alternatives (OR)." };
            for (var g = 0; g < _groupCount; g++)
                group.Items.Add("Group " + (g + 1));
            group.SelectedIndex = Math.Min(link.Group, _groupCount - 1);
            group.SelectionChanged += (s, e) => { current.Group = Math.Max(0, group.SelectedIndex); _selected = current; Refresh(); };
            var remove = new Button { Content = "Remove", Padding = new Thickness(6, 0, 6, 0) };
            remove.Click += (s, e) =>
            {
                _links.Remove(current);
                if (_selected == current)
                    _selected = null;
                Refresh();
            };
            var panel = new WrapPanel { Margin = new Thickness(0, 1, 0, 1) };
            panel.Children.Add(new Border
            {
                Width = 6,
                Background = GroupBrushes[link.Group % GroupBrushes.Length],
                Margin = new Thickness(0, 0, 6, 0)
            });
            panel.Children.Add(new TextBlock { Text = ColumnText(link.LeftInput, link.LeftColumn), VerticalAlignment = VerticalAlignment.Center });
            panel.Children.Add(op);
            panel.Children.Add(new TextBlock { Text = ColumnText(link.RightInput, link.RightColumn), VerticalAlignment = VerticalAlignment.Center });
            panel.Children.Add(trim);
            if (_groupCount > 1)
                panel.Children.Add(group);
            panel.Children.Add(remove);
            var row = new Border
            {
                Child = panel,
                Padding = new Thickness(2),
                Background = link == _selected ? new SolidColorBrush(Color.FromRgb(0xE8, 0xF0, 0xFB)) : Brushes.Transparent
            };
            row.MouseLeftButtonDown += (s, e) => { _selected = current; Refresh(); };
            return row;
        }

        string ColumnText(int input, string column)
        {
            if (input < 1 || input > _inputs.Count)
                return "Input " + input + " (not connected): " + column;
            var table = _inputs[input - 1];
            int at = ExcelColumns.IndexOf(table, column);
            return "Input " + input + ": " + (at >= 0 ? ExcelColumns.Label(table, at) : column + " (missing)");
        }

        string Describe(MatchLink link)
        {
            return ColumnText(link.LeftInput, link.LeftColumn) + "  " + MatchLinks.OpLabel(link.Op) + "  " +
                ColumnText(link.RightInput, link.RightColumn) + (link.Trim ? " (ignoring extra spaces)" : "");
        }

        // How the links do on the first rows of the sheet being changed, with a few example pairs.
        void Preview(string formula)
        {
            _summary.Foreground = Brushes.Black;
            _examples.Text = "";
            if (_handWritten)
            {
                _summary.Text = "";
                return;
            }
            int output = _output >= 1 && _output <= _inputs.Count ? _output : 1;
            var table = _inputs[output - 1];
            if (string.IsNullOrEmpty(formula))
            {
                _summary.Text = "No links: each row is paired with the row at the same position on the other sheets.";
                return;
            }
            try
            {
                var matcher = new RowMatcher(_inputs, output, formula, false);
                int rows = Math.Min(table.Rows.Count, PreviewRows);
                int matched = 0;
                int several = 0;
                var examples = new List<string>();
                for (var r = 0; r < rows; r++)
                {
                    matcher.MoveTo(r);
                    if (!matcher.Matched)
                        continue;
                    matched++;
                    if (matcher.MatchCount > 1)
                        several++;
                    if (examples.Count < 3)
                        examples.Add(Example(r, matcher));
                }
                _summary.Text = matched + " of " + rows + (rows < table.Rows.Count ? " (first) " : " ") + "rows matched" +
                    (several > 0 ? "; " + several + " matched more than one row (the first is used)" : "") + ".";
                _examples.Text = examples.Count == 0 ? "" : "For example:\n" + string.Join("\n", examples.ToArray());
            }
            catch (Exception ex)
            {
                _summary.Foreground = Brushes.Firebrick;
                _summary.Text = ex.Message;
            }
        }

        string Example(int row, RowMatcher matcher)
        {
            var parts = new List<string>();
            int output = _output >= 1 && _output <= _inputs.Count ? _output : 1;
            parts.Add("Row " + (row + 1));
            for (var i = 1; i <= _inputs.Count; i++)
            {
                if (i == output)
                    continue;
                var match = matcher.RowOf(i);
                if (match != null)
                    parts.Add("input " + i + " row " + (_inputs[i - 1].Rows.IndexOf(match) + 1));
            }
            // The values of the first group whose links all hold for the rows found.
            var values = new List<string>();
            var groups = new SortedDictionary<int, List<MatchLink>>();
            foreach (var link in _links)
            {
                List<MatchLink> list;
                if (!groups.TryGetValue(link.Group, out list))
                    groups.Add(link.Group, list = new List<MatchLink>());
                list.Add(link);
            }
            foreach (var group in groups.Values)
            {
                bool holds;
                try
                {
                    holds = ExpressionEngine.ToBool(ExpressionEngine.Evaluate(MatchLinks.ToFormula(group), name =>
                    {
                        object v;
                        matcher.TryFind(name, out v);
                        return v;
                    }));
                }
                catch
                {
                    holds = false;
                }
                if (!holds)
                    continue;
                foreach (var link in group)
                    values.Add(Value(link.LeftInput, link.LeftColumn, matcher) + " " + MatchLinks.OpLabel(link.Op) + " " +
                        Value(link.RightInput, link.RightColumn, matcher));
                if (groups.Count > 1)
                    values.Insert(0, "group " + (group[0].Group + 1));
                break;
            }
            return "  " + string.Join(" ↔ ", parts.ToArray()) + "   (" + string.Join(", ", values.ToArray()) + ")";
        }

        string Value(int input, string column, RowMatcher matcher)
        {
            object value;
            matcher.TryFind(input + "_" + column, out value);
            var text = ExpressionEngine.ToText(value);
            return "\"" + (text.Length > 20 ? text.Substring(0, 20) + "..." : text) + "\"";
        }
    }
}

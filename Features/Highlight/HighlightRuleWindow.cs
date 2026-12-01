using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Highlight
{
    // Creates or edits one rule of the Highlight step. The step lists its rules; this window holds the form.
    sealed class HighlightRuleWindow : Window
    {
        static readonly string[] Ops = { "==", "!=", ">", ">=", "<", "<=", "contains", "startsWith", "endsWith", "isEmpty", "isNotEmpty" };

        readonly IList<DataTable> _inputs;
        readonly int _output;
        readonly DataTable _input;
        readonly int _number;
        readonly List<string> _buildNames = new List<string>();
        readonly ComboBox _target = new ComboBox();
        readonly StackPanel _columnsPanel = new StackPanel { Margin = new Thickness(0, 0, 0, 4) };
        readonly TextBox _condition = new TextBox { Margin = new Thickness(0, 0, 6, 0) };
        readonly TextBlock _hint = new TextBlock { Foreground = Brushes.Gray, Margin = new Thickness(0, 0, 0, 4), TextWrapping = TextWrapping.Wrap };
        readonly ComboBox _buildColumn = new ComboBox { Margin = new Thickness(0, 0, 0, 4) };
        readonly ComboBox _buildOp = new ComboBox { Margin = new Thickness(0, 0, 6, 0) };
        readonly TextBox _buildValue = new TextBox { Margin = new Thickness(0, 0, 6, 0), ToolTip = "A number, text, or a built-in such as $Today." };
        readonly CellStylePicker _style = new CellStylePicker();
        readonly CheckBox _stop = new CheckBox { Content = "When this rule matches, later rules skip that row (or cell)", Margin = new Thickness(0, 6, 0, 0) };
        readonly TextBlock _error = new TextBlock
        {
            Foreground = Brushes.Firebrick,
            TextWrapping = TextWrapping.Wrap,
            Margin = new Thickness(0, 0, 0, 8),
            Visibility = Visibility.Collapsed
        };
        List<Pick> _picks = new List<Pick>();
        HighlightRule _result;

        // output: the styled input (1 = first); 0 styles each input on its own, so there are no lookups.
        HighlightRuleWindow(Window owner, IList<DataTable> inputs, int output, HighlightRule seed, int number)
        {
            _inputs = inputs;
            _output = output;
            _input = output > 0 ? inputs[output - 1] : inputs[0];
            _number = number;
            var s = seed ?? NewRule();

            Title = seed == null ? "Add highlight rule" : "Edit highlight rule";
            Owner = owner;
            WindowStartupLocation = owner != null ? WindowStartupLocation.CenterOwner : WindowStartupLocation.CenterScreen;
            ResizeMode = ResizeMode.CanResize;
            Height = 640;
            MinHeight = 300;
            MinWidth = 280;
            Width = 620;

            FormulaField.Watch(_condition);
            _target.Items.Add("The whole row, when the condition is true");
            _target.Items.Add("Each cell in the columns below, tested on its own ($Value)");
            _target.Items.Add("The columns below, in rows where the condition is true");
            _target.SelectedIndex = Math.Max(0, Math.Min((int)s.Target, 2));
            _target.SelectionChanged += (sender, e) => UpdateTarget();

            var columnItems = new ItemsControl { ItemTemplate = PickTemplate() };
            _columnsPanel.Children.Add(new ScrollViewer
            {
                MaxHeight = 90,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Content = columnItems
            });

            _buildOp.SelectedIndex = 0;
            foreach (var op in Ops)
                _buildOp.Items.Add(op);
            var use = new Button { Content = "Use", Width = 50 };
            use.Click += Build_Click;
            var buildGrid = new StackPanel();

            buildGrid.Children.Add(_buildOp);
            buildGrid.Children.Add(_buildValue);
            buildGrid.Children.Add(use);
            var build = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
            build.Children.Add(_buildColumn);
            build.Children.Add(buildGrid);

            var help = new Button { Content = "Help...", Width = 60 };
            help.Click += (sender, e) => ExpressionHelp.Show(this,
                "A condition is a formula that is true or false. $Qty or $A is a column of the row (A = 1st); $Value is the cell itself when each cell is tested on its own. " +
                "Compare with == != > >= < <=, join with && (and) || (or), and use the functions below." +
                (Joint ? " $2_Status or $2_A reads the matched row of input 2 (blank when none), and $Matched is TRUE when the match formula found the rows. $MatchCount2 counts input 2's matching rows; $Sum2_Qty, $Avg2_Qty, $Min2_Qty, $Max2_Qty and $Join2_Name work over all of them." : ""));
            var conditionRow = new StackPanel { Margin = new Thickness(0, 0, 0, 2) };

            var conditionLabel = new TextBlock { Text = "Condition", VerticalAlignment = VerticalAlignment.Center };

            conditionRow.Children.Add(conditionLabel);
            conditionRow.Children.Add(_condition);
            conditionRow.Children.Add(help);

            var targetRow = new StackPanel { Margin = new Thickness(0, 0, 0, 4) };

            var targetLabel = new TextBlock { Text = "Style", VerticalAlignment = VerticalAlignment.Center };

            targetRow.Children.Add(targetLabel);
            targetRow.Children.Add(_target);

            var ok = new Button { Content = "OK", Width = 80, Margin = new Thickness(0, 0, 8, 0), IsDefault = true };
            ok.Click += Ok_Click;
            var cancel = new Button { Content = "Cancel", Width = 80, IsCancel = true };
            var buttons = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 8, 0, 0) };
            buttons.Children.Add(ok);
            buttons.Children.Add(cancel);

            var root = new StackPanel { Margin = new Thickness(12) };
            root.Children.Add(targetRow);
            root.Children.Add(_columnsPanel);
            root.Children.Add(conditionRow);
            root.Children.Add(_hint);
            root.Children.Add(new Expander { Header = "Build a condition", Margin = new Thickness(0, 0, 0, 6), Content = build });
            if (Joint)
                root.Children.Add(new Expander { Header = "Common checks against other sheets", Margin = new Thickness(0, 0, 0, 6), Content = PresetPanel() });
            root.Children.Add(new TextBlock { Text = "Look", FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 4, 0, 4) });
            root.Children.Add(_style);
            root.Children.Add(_stop);
            root.Children.Add(_error);
            root.Children.Add(buttons);
            Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("/OfficeWorkAssistant;component/Excel/EditorStyles.xaml", UriKind.Relative) });
            Content = new ScrollViewer { Content = root, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled };

            LoadRule(s, columnItems);
            UpdateTarget();
        }

        // One-click conditions for the usual comparisons with a lookup sheet.
        FrameworkElement PresetPanel()
        {
            var presets = new ComboBox { Margin = new Thickness(0, 0, 0, 4) };
            var formulas = new List<Func<string>>();
            for (var n = 1; n <= _inputs.Count; n++)
            {
                if (n == _output)
                    continue;
                var input = n;
                var table = _inputs[n - 1];
                presets.Items.Add("Missing from input " + input);
                formulas.Add(() => "$MatchCount" + input + " == 0");
                presets.Items.Add("Found more than once on input " + input);
                formulas.Add(() => "$MatchCount" + input + " > 1");
                presets.Items.Add("Differs from input " + input + " in the column picked under Build a condition");
                formulas.Add(() =>
                {
                    int picked = _buildColumn.SelectedIndex;
                    string unused;
                    if (picked < 0 || picked >= _buildNames.Count || _buildNames[picked] == "$Value" ||
                        RowMatcher.Numbered(_buildNames[picked].Substring(1), out unused) > 0)
                        return null;
                    // The same header on the other sheet, or the same letter when it has none.
                    string own = _buildNames[picked].Substring(1);
                    int at = ExcelColumns.IndexOf(_input, own);
                    string header = at >= 0 ? ExcelFile.Header(_input.Columns[at]) : own;
                    var other = ExcelFile.FindColumn(table, header);
                    string theirs = other != null ? ExcelColumns.FormulaName(table, other.Ordinal) : own;
                    return "$MatchCount" + input + " > 0 && $" + own + " != $" + input + "_" + theirs;
                });
            }
            presets.SelectedIndex = 0;
            var use = new Button { Content = "Use", Width = 50, HorizontalAlignment = HorizontalAlignment.Left };
            use.Click += (sender, e) =>
            {
                if (presets.SelectedIndex < 0)
                    return;
                var text = formulas[presets.SelectedIndex]();
                if (text == null)
                {
                    _error.Text = "Pick a column of the styled sheet under Build a condition first.";
                    _error.Visibility = Visibility.Visible;
                    return;
                }
                _error.Visibility = Visibility.Collapsed;
                _condition.Text = text;
            };
            var panel = new StackPanel();
            panel.Children.Add(presets);
            panel.Children.Add(use);
            return panel;
        }

        bool Joint
        {
            get { return _output > 0 && _inputs.Count > 1; }
        }

        static DataTemplate PickTemplate()
        {
            var template = new DataTemplate();
            var box = new FrameworkElementFactory(typeof(CheckBox));
            box.SetBinding(System.Windows.Controls.Primitives.ToggleButton.IsCheckedProperty, new System.Windows.Data.Binding("Include") { Mode = System.Windows.Data.BindingMode.TwoWay });
            box.SetBinding(ContentControl.ContentProperty, new System.Windows.Data.Binding("Label"));
            box.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 0, 12, 4));
            template.VisualTree = box;
            return template;
        }

        static HighlightRule NewRule()
        {
            return new HighlightRule { Style = new CellStyle { Fill = NamedColors.ToHex("Light red") } };
        }

        void LoadRule(HighlightRule rule, ItemsControl columnItems)
        {
            var on = new HashSet<int>();
            foreach (var c in rule.Columns ?? new List<string>())
            {
                int i = ExcelColumns.IndexOf(_input, c);
                if (i >= 0)
                    on.Add(i);
            }
            _picks = new List<Pick>();
            for (var i = 0; i < _input.Columns.Count; i++)
                _picks.Add(new Pick { Index = i, Label = ExcelColumns.Label(_input, i), Include = on.Contains(i) });
            columnItems.ItemsSource = _picks;
            _condition.Text = rule.Condition ?? "";
            _style.Value = rule.Style;
            _stop.IsChecked = rule.StopIfTrue;
        }

        // Returns the rule the user saved, or null when the window was cancelled.
        public static HighlightRule Edit(Window owner, IList<DataTable> inputs, int output, HighlightRule seed, int number)
        {
            var win = new HighlightRuleWindow(owner, inputs, output, seed, number);
            return win.ShowDialog() == true ? win._result : null;
        }

        void UpdateTarget()
        {
            bool cells = _target.SelectedIndex == (int)HighlightTarget.Cells;
            _columnsPanel.Visibility = _target.SelectedIndex == (int)HighlightTarget.Row ? Visibility.Collapsed : Visibility.Visible;
            _hint.Text = cells
                ? "Checked for each picked cell. $Value is that cell: $Value < 0, $Value > $Today, ISBLANK($Value). Other columns of the row work too."
                : "Checked for each row: $Status == \"Late\", $Qty > 10 && $Price < 5, $Due < $Today, CONTAINS($Name, \"Ltd\").";

            if (Joint)
                _hint.Text += " Other sheets: $2_Status, $3_A, ... and $Matched, $MatchCount2, $Sum2_Qty.";
            var items = new List<string>();
            _buildNames.Clear();
            if (cells)
            {
                items.Add("This cell ($Value)");
                _buildNames.Add("$Value");
            }
            for (var i = 0; i < _input.Columns.Count; i++)
            {
                items.Add(ExcelColumns.Label(_input, i));
                _buildNames.Add("$" + ExcelColumns.FormulaName(_input, i));
            }
            for (var n = 1; Joint && n <= _inputs.Count; n++)
            {
                if (n == _output)
                    continue;
                var table = _inputs[n - 1];
                for (var i = 0; i < table.Columns.Count; i++)
                {
                    items.Add("Input " + n + ": " + ExcelColumns.Label(table, i));
                    _buildNames.Add("$" + n + "_" + ExcelColumns.FormulaName(table, i));
                }
            }
            int keep = _buildColumn.SelectedIndex;
            _buildColumn.ItemsSource = items;
            _buildColumn.SelectedIndex = items.Count == 0 ? -1 : Math.Max(0, Math.Min(keep, items.Count - 1));
        }

        void Build_Click(object sender, RoutedEventArgs e)
        {
            int picked = _buildColumn.SelectedIndex;
            if (picked < 0)
                return;
            string name = _buildNames[picked];

            string op = Ops[Math.Max(0, _buildOp.SelectedIndex)];
            string value = _buildValue.Text.Trim();
            string text;
            if (op == "isEmpty")
                text = "ISBLANK(" + name + ")";
            else if (op == "isNotEmpty")
                text = "!ISBLANK(" + name + ")";
            else if (op == "contains")
                text = "CONTAINS(" + name + ", " + Quote(value) + ")";
            else if (op == "startsWith")
                text = "STARTSWITH(" + name + ", " + Quote(value) + ")";
            else if (op == "endsWith")
                text = "ENDSWITH(" + name + ", " + Quote(value) + ")";
            else
                text = name + " " + op + " " + Literal(value);
            _condition.Text = text;
        }

        // Numbers and $built-ins as they are; anything else as quoted text.
        static string Literal(string value)
        {
            double d;
            if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                return value;
            if (value.StartsWith("$", StringComparison.Ordinal) && ExpressionEngine.Validate(value) == null)
                return value;
            return Quote(value);
        }

        static string Quote(string value)
        {
            return value.IndexOf('"') >= 0 ? "'" + value + "'" : "\"" + value + "\"";
        }

        HighlightRule EditorRule()
        {
            var rule = new HighlightRule
            {
                Condition = _condition.Text.Trim(),
                Target = (HighlightTarget)Math.Max(0, _target.SelectedIndex),
                Style = _style.Value,
                StopIfTrue = _stop.IsChecked == true
            };
            if (rule.Target != HighlightTarget.Row)
            {
                foreach (var p in _picks)
                {
                    if (p.Include)
                        rule.Columns.Add(ExcelColumns.Letter(p.Index));
                }
            }
            return rule;
        }

        void Ok_Click(object sender, RoutedEventArgs e)
        {
            var rule = EditorRule();
            var error = HighlightWork.Validate(rule, _number);
            if (error != null)
            {
                _error.Text = error;
                _error.Visibility = Visibility.Visible;
                return;
            }
            _result = rule;
            DialogResult = true;
        }

        public sealed class Pick
        {
            public int Index { get; set; }
            public string Label { get; set; }
            public bool Include { get; set; }
        }
    }
}

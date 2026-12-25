using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.Highlight
{
    public partial class HighlightPage : UserControl
    {
        readonly IList<DataTable> _inputs;
        readonly IList<string> _labels;
        readonly Action<HighlightSettings> _use;
        readonly List<HighlightRule> _rules = new List<HighlightRule>();
        // 1, 2, ... = the sheet styled; 0 = every input styled on its own.
        int _output;

        // Not edited here, only kept.
        readonly bool _styleEach;
        readonly bool _selfLookup;

        public HighlightPage(IList<DataTable> inputs, IList<string> labels, HighlightSettings settings, Action<HighlightSettings> use)
        {
            InitializeComponent();
            _inputs = inputs;
            _labels = labels;
            _use = use;
            var s = settings ?? new HighlightSettings { OutputInput = 1 };
            _styleEach = s.StyleEach;
            _selfLookup = s.SelfLookup;
            InputInfo.Text = (inputs.Count == 1 ? labels[0] + " - c" : "C") + "olours show in the result below and are written by the Save step. " +
                "Put this step right before Save: most other steps drop the colours.";
            if (s.Rules != null)
                _rules.AddRange(s.Rules);

            if (inputs.Count == 1)
            {
                // One sheet: nothing to pick or match. Keep an older step's 0, which means the same here.
                SheetsPanel.Visibility = Visibility.Collapsed;
                _output = s.OutputInput == 0 ? 0 : 1;
                MatchFormula.Text = "";
            }
            else
            {
                var columns = new List<string>();
                for (int i = 0; i < inputs.Count; i++)
                {
                    OutputSheet.Items.Add("Input " + (i + 1) + " - " + labels[i]);
                    columns.Add("Input " + (i + 1) + " ($" + (i + 1) + "_A for column A)\n" +
                        string.Join(", ", ExcelColumns.Labels(inputs[i])));
                }
                OutputSheet.Items.Add("Each input on its own (no lookups)");
                InputColumns.Text = string.Join("\n\n", columns);
                MatchHint.Text = "For example, $1_ID == $2_ID. Leave blank to pair rows by position. " +
                    "Conditions read the other sheets as $2_Status, $3_A, ... $Matched is TRUE when the rows were found, " +
                    "$MatchCount2 counts input 2's matching rows, and $Sum2_Qty, $Avg2_Qty, $Min2_Qty, $Max2_Qty, $Join2_Name " +
                    "work over all of them.";
                MatchFormula.Text = s.MatchFormula ?? "";
                LastMatch.IsChecked = s.LastMatch;
                FormulaField.WatchOptional(MatchFormula);
                _output = s.OutputInput;
                OutputSheet.SelectedIndex = s.OutputInput == 0 ? inputs.Count : s.OutputInput <= inputs.Count ? s.OutputInput - 1 : -1;
                if (OutputSheet.SelectedIndex < 0)
                    _output = -1;
                MatchPanel.Visibility = _output == 0 ? Visibility.Collapsed : Visibility.Visible;
            }
            RebuildRules();
            // Show how the saved settings do on the current data; nothing is applied.
            if (_rules.Count > 0 && _output >= 0)
            {
                try
                {
                    Status.Text = Summary(Current());
                }
                catch (Exception ex)
                {
                    Status.Text = ex.Message;
                }
            }
        }

        HighlightSettings Current()
        {
            var formula = MatchFormula.Text.Trim();
            var s = new HighlightSettings
            {
                OutputInput = _output,
                MatchFormula = _output == 0 || _inputs.Count == 1 || formula.Length == 0 ? null : formula,
                LastMatch = _output > 0 && _inputs.Count > 1 && LastMatch.IsChecked == true,
                StyleEach = _styleEach && _output == 1,
                SelfLookup = _selfLookup && _output == 1
            };
            s.Rules.AddRange(_rules);
            return s;
        }

        // Runs the rules on every input they apply to and describes the first; throws on a setup error.
        string Summary(HighlightSettings s)
        {
            if (s.OutputInput > 0)
                return HighlightWork.Describe(HighlightWork.Apply(_inputs, s.OutputInput, s, true), s.LastMatch);
            string first = null;
            foreach (var input in _inputs)
            {
                var text = HighlightWork.Describe(HighlightWork.Apply(new[] { input }, 1, s, true), false);
                if (first == null)
                    first = text;
            }
            return first + (_inputs.Count > 1 ? " (first input)" : "");
        }

        // The sheet whose columns the rules pick; the first one when each input is styled on its own.
        DataTable Styled
        {
            get { return _output > 0 && _output <= _inputs.Count ? _inputs[_output - 1] : _inputs[0]; }
        }

        // Opens the visual match builder on the connected sheets; OK puts its formula in the match formula box.
        void MatchBuilder_Click(object sender, RoutedEventArgs e)
        {
            if (_output < 1)
            {
                Notices.Show(this, "Select the sheet to style first.", "Highlight", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            var formula = MatchBuilderWindow.Edit(Window.GetWindow(this), _inputs, _labels, _output, MatchFormula.Text.Trim());
            if (formula == null || formula == MatchFormula.Text.Trim())
                return;
            MatchFormula.Text = formula;
            // The pipeline applies this editor by itself after a click inside it; the window's clicks never reach it.
            RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
        }

        void OutputSheet_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (OutputSheet.SelectedIndex < 0)
                return;
            _output = OutputSheet.SelectedIndex == _inputs.Count ? 0 : OutputSheet.SelectedIndex + 1;
            MatchPanel.Visibility = _output == 0 ? Visibility.Collapsed : Visibility.Visible;
            RebuildRules();
        }

        void RebuildRules()
        {
            RulePanel.Children.Clear();
            if (_rules.Count == 0)
            {
                RulePanel.Children.Add(new TextBlock { Text = "No rules yet.", Foreground = Brushes.Gray, Margin = new Thickness(0, 0, 0, 4) });
                return;
            }
            for (var i = 0; i < _rules.Count; i++)
            {
                var index = i;
                var text = (i + 1).ToString(CultureInfo.InvariantCulture) + ". " + RuleText(_rules[i]);
                var edit = new Button { Content = "Edit", Width = 56, Margin = new Thickness(0, 0, 6, 0) };
                edit.Click += (s, e) => EditRule(index);
                var up = new Button { Content = "Up", Width = 44, Margin = new Thickness(0, 0, 6, 0), ToolTip = "Run this rule earlier." };
                up.Click += (s, e) => MoveRule(index, -1);
                var down = new Button { Content = "Down", Width = 52, Margin = new Thickness(0, 0, 6, 0), ToolTip = "Run this rule later." };
                down.Click += (s, e) => MoveRule(index, 1);
                var remove = new Button { Content = "Remove", Width = 64 };
                remove.Click += (s, e) => RemoveRule(index);
                var buttons = new WrapPanel { Margin = new Thickness(0, 4, 0, 4) };
                buttons.Children.Add(edit);
                buttons.Children.Add(up);
                buttons.Children.Add(down);
                buttons.Children.Add(remove);
                var row = new StackPanel { Margin = new Thickness(0, 0, 0, 8) };
                row.Children.Add(new TextBlock
                {
                    Text = text,
                    ToolTip = text,
                    TextWrapping = TextWrapping.Wrap,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(0, 0, 8, 0)
                });
                row.Children.Add(buttons);
                RulePanel.Children.Add(row);
            }
        }

        // "Columns B - Status when $Qty > 10 -> yellow fill" reads better than the stored letters.
        string RuleText(HighlightRule rule)
        {
            string where;
            if (rule.Target == HighlightTarget.Row)
                where = "Row";
            else
            {
                var input = Styled;
                var names = new List<string>();
                foreach (var c in rule.Columns ?? new List<string>())
                {
                    var at = ExcelColumns.IndexOf(input, c);
                    names.Add(at >= 0 ? ExcelColumns.Label(input, at) : c);
                }
                where = (rule.Target == HighlightTarget.Cells ? "Cells " : "Columns ") + string.Join(", ", names.ToArray());
            }
            return where + " when " + rule.Condition + " -> " + (rule.Style ?? new CellStyle()).Describe() + (rule.StopIfTrue ? " (stop)" : "");
        }

        void Add_Click(object sender, RoutedEventArgs e)
        {
            EditRule(-1);
        }

        // index -1 adds a new rule.
        void EditRule(int index)
        {
            if (_output < 0)
            {
                Notices.Show(this, "Select the sheet to style first.", "Highlight", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            var seed = index >= 0 ? _rules[index] : null;
            var rule = HighlightRuleWindow.Edit(Window.GetWindow(this), _inputs, _output, seed, index >= 0 ? index + 1 : _rules.Count + 1);
            if (rule == null)
                return;
            if (index >= 0)
                _rules[index] = rule;
            else
                _rules.Add(rule);
            RulesChanged();
        }

        void RemoveRule(int index)
        {
            _rules.RemoveAt(index);
            RulesChanged();
        }

        void MoveRule(int index, int delta)
        {
            var target = index + delta;
            if (target < 0 || target >= _rules.Count)
                return;
            var rule = _rules[index];
            _rules[index] = _rules[target];
            _rules[target] = rule;
            RulesChanged();
        }

        // The pipeline applies this editor by itself after a click inside it; the dialog's clicks never reach it.
        void RulesChanged()
        {
            RebuildRules();
            RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
        }

        void Apply_Click(object sender, RoutedEventArgs e)
        {
            if (_output < 0)
            {
                Status.Text = "Select the sheet to style.";
                Notices.Show(this, "Select the sheet to style.", "Highlight", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            if (_output > 0 && _inputs.Count > 1 && !FormulaField.Ok(MatchFormula))
            {
                Notices.Show(this, "Enter a valid match formula.", "Highlight", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            var s = Current();
            if (s.Rules.Count == 0)
            {
                Status.Text = "Add a rule first.";
                return;
            }
            try
            {
                Status.Text = Summary(s);
            }
            catch (Exception ex)
            {
                Status.Text = ex.Message;
                Notices.Show(this, ex.Message, "Highlight", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            _use(s);
        }
    }
}

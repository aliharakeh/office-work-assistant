using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Data;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using OfficeWorkAssistant.Excel;
using OfficeWorkAssistant.Expressions;

namespace OfficeWorkAssistant.Features.GroupRows
{
    public partial class GroupRowsPage : UserControl
    {
        // The rules a column can pick, in the order shown. Formula columns of their own are added with a button.
        static readonly GroupRule[] Rules =
        {
            GroupRule.FirstNonBlank, GroupRule.First, GroupRule.Last, GroupRule.LastNonBlank,
            GroupRule.Sum, GroupRule.Count, GroupRule.CountDistinct, GroupRule.Average, GroupRule.Min, GroupRule.Max,
            GroupRule.Join, GroupRule.JoinDistinct, GroupRule.FromLargest, GroupRule.FromSmallest, GroupRule.Formula, GroupRule.Drop
        };

        readonly DataTable _input;
        readonly Action<GroupRowsSettings> _use;
        readonly List<Pick> _picks = new List<Pick>();
        readonly ObservableCollection<ColumnRow> _rows = new ObservableCollection<ColumnRow>();
        readonly List<string> _choices = new List<string>();
        readonly List<GroupRule> _defaultRules = new List<GroupRule>();

        public GroupRowsPage(DataTable input, string label, GroupRowsSettings settings, Action<GroupRowsSettings> use)
        {
            InitializeComponent();
            _input = input;
            _use = use;
            InputInfo.Text = label + " - " + input.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " rows";
            var s = settings ?? new GroupRowsSettings();

            _choices.Add("Same as the other columns");
            foreach (var rule in Rules)
                _choices.Add(GroupRowsWork.RuleLabel(rule));
            var defaults = new List<string>();
            foreach (var rule in Rules)
            {
                // The default cannot need a formula: each column would need its own.
                if (GroupRowsWork.NeedsFormula(rule))
                    continue;
                _defaultRules.Add(rule);
                defaults.Add(GroupRowsWork.RuleLabel(rule));
            }
            DefaultRuleBox.ItemsSource = defaults;
            DefaultRuleBox.SelectedIndex = Math.Max(0, _defaultRules.IndexOf(s.DefaultRule));

            var keys = new HashSet<int>();
            foreach (var k in s.Keys)
            {
                int i = ExcelColumns.IndexOf(input, k);
                if (i >= 0)
                    keys.Add(i);
            }
            var byColumn = new Dictionary<int, GroupColumn>();
            foreach (var c in s.Columns)
            {
                if (c == null)
                    continue;
                int i = string.IsNullOrWhiteSpace(c.Column) ? -1 : ExcelColumns.IndexOf(input, c.Column);
                if (i >= 0)
                    byColumn[i] = c;
            }
            for (var i = 0; i < input.Columns.Count; i++)
            {
                var pick = new Pick(this) { Letter = ExcelColumns.Letter(i), Label = ExcelColumns.Label(input, i) };
                pick.SetInclude(keys.Contains(i));
                _picks.Add(pick);
                GroupColumn c;
                byColumn.TryGetValue(i, out c);
                var row = new ColumnRow(_choices)
                {
                    Letter = ExcelColumns.Letter(i),
                    Name = ExcelColumns.Label(input, i),
                    Text = c == null ? "" : GroupRowsWork.NeedsSeparator(c.Rule) ? c.Separator : c.Formula,
                    Header = c == null ? "" : c.Header
                };
                row.RuleIndex = c == null ? 0 : Array.IndexOf(Rules, c.Rule) + 1;
                _rows.Add(row);
            }
            foreach (var c in s.Columns)
            {
                if (c != null && string.IsNullOrWhiteSpace(c.Column))
                    _rows.Add(NewColumn(c.Header, c.Formula));
            }
            KeyList.ItemsSource = _picks;
            ColumnList.ItemsSource = _rows;
            UpdateKeys();

            FormulaField.Watch(FormulaBox, () => ByFormulaBox != null && ByFormulaBox.IsChecked == true);
            FormulaBox.Text = s.KeyFormula ?? "";
            ByFormulaBox.IsChecked = s.UseFormula;
            ByColumnsBox.IsChecked = !s.UseFormula;
            IgnoreCaseBox.IsChecked = s.IgnoreCase;
            TrimBox.IsChecked = s.TrimSpaces;
            CountBox.Text = s.CountHeader ?? "";
            ConflictBox.Text = s.ConflictHeader ?? "";
        }

        ColumnRow NewColumn(string header, string formula)
        {
            var row = new ColumnRow(_choices) { Letter = "", Name = "New column", Header = header ?? "", Text = formula ?? "" };
            row.RuleIndex = Array.IndexOf(Rules, GroupRule.Formula) + 1;
            return row;
        }

        // Key columns keep their value; their rule is not used.
        void UpdateKeys()
        {
            bool byColumns = ByColumnsBox.IsChecked != false;
            for (int i = 0; i < _picks.Count && i < _rows.Count; i++)
                _rows[i].IsKey = byColumns && _picks[i].Include;
        }

        void Mode_Changed(object sender, RoutedEventArgs e)
        {
            if (FormulaPanel == null || ColumnsPanel == null)
                return;
            bool formula = ByFormulaBox.IsChecked == true;
            FormulaPanel.Visibility = formula ? Visibility.Visible : Visibility.Collapsed;
            ColumnsPanel.Visibility = formula ? Visibility.Collapsed : Visibility.Visible;
            FormulaField.Refresh(FormulaBox);
            UpdateKeys();
        }

        void Help_Click(object sender, RoutedEventArgs e)
        {
            ExpressionHelp.Show(Window.GetWindow(this),
                "The key formula is worked out for each row; rows that give the same result are grouped into one. $Name or $A is a column of the row (A = 1st).");
        }

        void Add_Click(object sender, RoutedEventArgs e)
        {
            _rows.Add(NewColumn("", ""));
        }

        void Remove_Click(object sender, RoutedEventArgs e)
        {
            var row = ((FrameworkElement)sender).DataContext as ColumnRow;
            if (row != null && row.IsNew)
                _rows.Remove(row);
        }

        void Apply_Click(object sender, RoutedEventArgs e)
        {
            if (ByFormulaBox.IsChecked == true && !FormulaField.Check(FormulaBox))
                return;
            var s = new GroupRowsSettings
            {
                UseFormula = ByFormulaBox.IsChecked == true,
                KeyFormula = FormulaBox.Text.Trim(),
                IgnoreCase = IgnoreCaseBox.IsChecked == true,
                TrimSpaces = TrimBox.IsChecked == true,
                DefaultRule = DefaultRuleBox.SelectedIndex < 0 ? GroupRule.FirstNonBlank : _defaultRules[DefaultRuleBox.SelectedIndex],
                CountHeader = CountBox.Text.Trim(),
                ConflictHeader = ConflictBox.Text.Trim()
            };
            foreach (var p in _picks)
            {
                if (p.Include)
                    s.Keys.Add(p.Letter);
            }
            foreach (var row in _rows)
            {
                if (!row.IsNew && row.RuleIndex <= 0)
                    continue;
                var rule = row.IsNew ? GroupRule.Formula : Rules[row.RuleIndex - 1];
                s.Columns.Add(new GroupColumn
                {
                    Column = row.Letter,
                    Header = (row.Header ?? "").Trim(),
                    Rule = rule,
                    Separator = GroupRowsWork.NeedsSeparator(rule) ? row.Text ?? "" : ", ",
                    Formula = GroupRowsWork.NeedsFormula(rule) ? (row.Text ?? "").Trim() : ""
                });
            }
            DataTable result;
            try
            {
                result = GroupRowsWork.Run(_input, s);
            }
            catch (Exception ex)
            {
                Notices.Show(this, ex.Message, "Group rows", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            Status.Text = _input.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " rows in, " +
                result.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " grouped rows out.";
            _use(s);
        }

        public sealed class Pick
        {
            readonly GroupRowsPage _page;
            bool _include;

            public Pick(GroupRowsPage page)
            {
                _page = page;
            }

            public string Letter { get; set; }
            public string Label { get; set; }

            public bool Include
            {
                get { return _include; }
                set
                {
                    _include = value;
                    _page.UpdateKeys();
                }
            }

            public void SetInclude(bool value)
            {
                _include = value;
            }
        }

        public sealed class ColumnRow : INotifyPropertyChanged
        {
            int _rule;
            bool _key;
            string _text = "";
            string _header = "";

            public ColumnRow(List<string> choices)
            {
                Choices = choices;
            }

            public event PropertyChangedEventHandler PropertyChanged;

            public List<string> Choices { get; private set; }
            // Blank for a new formula column.
            public string Letter { get; set; }
            public string Name { get; set; }
            public bool IsNew { get { return string.IsNullOrEmpty(Letter); } }
            public bool IsExisting { get { return !IsNew; } }
            public bool CanChoose { get { return !_key; } }

            public string Label
            {
                get { return Name + (_key ? "  (key: keeps its value)" : ""); }
            }

            public bool IsKey
            {
                get { return _key; }
                set
                {
                    if (_key == value)
                        return;
                    _key = value;
                    Changed("IsKey");
                    Changed("Label");
                    Changed("CanChoose");
                    Changed("TextShown");
                }
            }

            public int RuleIndex
            {
                get { return _rule; }
                set
                {
                    _rule = Math.Max(0, value);
                    Changed("RuleIndex");
                    Changed("TextShown");
                    Changed("TextHint");
                }
            }

            GroupRule? Rule
            {
                get { return _rule <= 0 || _rule > Rules.Length ? (GroupRule?)null : Rules[_rule - 1]; }
            }

            public bool TextShown
            {
                get
                {
                    var rule = Rule;
                    return !_key && rule.HasValue && (GroupRowsWork.NeedsFormula(rule.Value) || GroupRowsWork.NeedsSeparator(rule.Value));
                }
            }

            public string TextHint
            {
                get
                {
                    var rule = Rule;
                    if (!rule.HasValue)
                        return "";
                    if (GroupRowsWork.NeedsSeparator(rule.Value))
                        return "Separator";
                    if (rule.Value == GroupRule.Formula)
                        return "Formula on the grouped row, e.g. $Qty * $Price or $Total / $Rows";
                    return "Formula worked out for each row, e.g. $Date";
                }
            }

            public string Text
            {
                get { return _text; }
                set
                {
                    _text = value ?? "";
                    Changed("Text");
                }
            }

            public string Header
            {
                get { return _header; }
                set
                {
                    _header = value ?? "";
                    Changed("Header");
                }
            }

            void Changed(string name)
            {
                var handler = PropertyChanged;
                if (handler != null)
                    handler(this, new PropertyChangedEventArgs(name));
            }
        }
    }
}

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

namespace OfficeWorkAssistant.Features.Summarize
{
    public partial class SummarizePage : UserControl
    {
        static readonly SummaryFunction[] Functions =
        {
            SummaryFunction.Sum, SummaryFunction.Count, SummaryFunction.CountRows, SummaryFunction.CountDistinct,
            SummaryFunction.Average, SummaryFunction.Min, SummaryFunction.Max
        };

        readonly DataTable _input;
        readonly Action<SummarizeSettings> _use;
        readonly ObservableCollection<ValueRow> _values = new ObservableCollection<ValueRow>();
        readonly List<string> _labels;
        readonly List<string> _functionLabels = new List<string>();

        public SummarizePage(DataTable input, string label, SummarizeSettings settings, Action<SummarizeSettings> use)
        {
            InitializeComponent();
            _input = input;
            _use = use;
            InputInfo.Text = label + " - " + input.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " rows";
            var s = settings ?? new SummarizeSettings();

            _labels = new List<string>(ExcelColumns.Labels(input));
            foreach (var f in Functions)
                _functionLabels.Add(SummarizeWork.FunctionLabel(f));
            var groups = new List<string> { "(none - one row for the whole table)" };
            groups.AddRange(_labels);
            GroupColumnBox.ItemsSource = groups;
            GroupColumnBox.SelectedIndex = ExcelColumns.IndexOf(input, s.GroupBy) + 1;
            var splits = new List<string> { "(none)" };
            splits.AddRange(_labels);
            SplitBox.ItemsSource = splits;
            SplitBox.SelectedIndex = ExcelColumns.IndexOf(input, s.SplitBy) + 1;

            FormulaField.Watch(FormulaBox, () => ByFormulaBox != null && ByFormulaBox.IsChecked == true);
            FormulaBox.Text = s.GroupFormula ?? "";
            GroupHeaderBox.Text = s.GroupHeader ?? "";
            ByFormulaBox.IsChecked = s.UseGroupFormula;
            ByColumnBox.IsChecked = !s.UseGroupFormula;
            IgnoreCaseBox.IsChecked = s.IgnoreCase;
            SummaryModeBox.IsChecked = s.Mode == SummarizeMode.Summary;
            ProfileModeBox.IsChecked = s.Mode == SummarizeMode.ColumnProfile;

            foreach (var v in s.Values)
                _values.Add(new ValueRow(_labels, _functionLabels)
                {
                    FunctionIndex = Math.Max(0, Array.IndexOf(Functions, v.Function)),
                    ColumnIndex = ExcelColumns.IndexOf(input, v.Column),
                    Header = v.Header ?? ""
                });
            if (_values.Count == 0)
                _values.Add(FirstValue());
            ValueList.ItemsSource = _values;

            SortBox.SelectedIndex = (int)s.Sort;
            TopBox.Text = s.Top.ToString(CultureInfo.InvariantCulture);
            TotalBox.IsChecked = s.TotalRow;
            Group_Changed(null, null);
            Mode_Changed(null, null);
        }

        // A first guess: the sum of the first column that holds numbers, or else a row count.
        ValueRow FirstValue()
        {
            var row = new ValueRow(_labels, _functionLabels);
            for (int c = 0; c < _input.Columns.Count; c++)
            {
                int numbers = 0;
                foreach (DataRow r in _input.Rows)
                {
                    double d;
                    if (!(r[c] is DateTime) && ExpressionEngine.TryToNumber(r[c], out d))
                        numbers++;
                }
                if (numbers > 0 && numbers * 2 >= _input.Rows.Count)
                {
                    row.ColumnIndex = c;
                    row.FunctionIndex = Array.IndexOf(Functions, SummaryFunction.Sum);
                    return row;
                }
            }
            row.FunctionIndex = Array.IndexOf(Functions, SummaryFunction.CountRows);
            return row;
        }

        void Mode_Changed(object sender, RoutedEventArgs e)
        {
            if (SummaryPanel != null)
                SummaryPanel.Visibility = ProfileModeBox.IsChecked == true ? Visibility.Collapsed : Visibility.Visible;
        }

        void Group_Changed(object sender, RoutedEventArgs e)
        {
            if (FormulaPanel == null || GroupColumnBox == null)
                return;
            bool formula = ByFormulaBox.IsChecked == true;
            FormulaPanel.IsEnabled = formula;
            GroupColumnBox.IsEnabled = !formula;
            FormulaField.Refresh(FormulaBox);
        }

        void Help_Click(object sender, RoutedEventArgs e)
        {
            ExpressionHelp.Show(Window.GetWindow(this),
                "The formula is worked out for each row; rows with the same result make one summary row. $Name or $A is a column of the row (A = 1st).");
        }

        void Add_Click(object sender, RoutedEventArgs e)
        {
            _values.Add(FirstValue());
        }

        void Remove_Click(object sender, RoutedEventArgs e)
        {
            var row = ((FrameworkElement)sender).DataContext as ValueRow;
            if (row != null)
                _values.Remove(row);
        }

        void Apply_Click(object sender, RoutedEventArgs e)
        {
            bool profile = ProfileModeBox.IsChecked == true;
            if (!profile && ByFormulaBox.IsChecked == true && !FormulaField.Check(FormulaBox))
                return;
            int top;
            if (!int.TryParse(TopBox.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out top))
            {
                Notices.Show(this, "Enter how many rows to keep as a whole number (0 keeps all).", "Summarize", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            var s = new SummarizeSettings
            {
                Mode = profile ? SummarizeMode.ColumnProfile : SummarizeMode.Summary,
                UseGroupFormula = ByFormulaBox.IsChecked == true,
                GroupFormula = FormulaBox.Text.Trim(),
                GroupHeader = GroupHeaderBox.Text.Trim(),
                GroupBy = GroupColumnBox.SelectedIndex > 0 ? ExcelColumns.Letter(GroupColumnBox.SelectedIndex - 1) : "",
                SplitBy = SplitBox.SelectedIndex > 0 ? ExcelColumns.Letter(SplitBox.SelectedIndex - 1) : "",
                Sort = (SummarySort)Math.Max(0, SortBox.SelectedIndex),
                Top = top,
                TotalRow = TotalBox.IsChecked == true,
                IgnoreCase = IgnoreCaseBox.IsChecked == true
            };
            foreach (var row in _values)
            {
                var f = Functions[Math.Max(0, row.FunctionIndex)];
                if (f != SummaryFunction.CountRows && row.ColumnIndex < 0)
                {
                    Notices.Show(this, "Pick the column for each value, or remove the value.", "Summarize", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                s.Values.Add(new SummaryValue
                {
                    Function = f,
                    Column = f == SummaryFunction.CountRows ? "" : ExcelColumns.Letter(row.ColumnIndex),
                    Header = (row.Header ?? "").Trim()
                });
            }
            DataTable result;
            try
            {
                result = SummarizeWork.Run(_input, s);
            }
            catch (Exception ex)
            {
                Notices.Show(this, ex.Message, "Summarize", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            Status.Text = _input.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " rows in, " +
                result.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " summary rows and " +
                result.Columns.Count.ToString(CultureInfo.InvariantCulture) + " columns out.";
            _use(s);
        }

        public sealed class ValueRow : INotifyPropertyChanged
        {
            int _function;
            int _column = -1;
            string _header = "";

            public ValueRow(List<string> columns, List<string> functions)
            {
                Columns = columns;
                Functions = functions;
            }

            public event PropertyChangedEventHandler PropertyChanged;

            public List<string> Columns { get; private set; }
            public List<string> Functions { get; private set; }

            public int FunctionIndex
            {
                get { return _function; }
                set
                {
                    _function = Math.Max(0, value);
                    Changed("FunctionIndex");
                    Changed("NeedsColumn");
                }
            }

            public bool NeedsColumn
            {
                get { return SummarizePage.Functions[_function] != SummaryFunction.CountRows; }
            }

            public int ColumnIndex
            {
                get { return _column; }
                set
                {
                    _column = value;
                    Changed("ColumnIndex");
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
